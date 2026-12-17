"""Issue #98: access violations using IUIAutomation on 64-bit Python.

The search runs in a spawned child process so that an access violation
does not take down the test runner.  The child reports its premises
(apartment type, 64-bit explorer shell, generated constants) to a
JSON file; see `issue98_child`.
"""

import json
import multiprocessing
import struct
import sys
import tempfile
import unittest
from pathlib import Path

from comtypes.test import issue98_child

IS_64BIT = struct.calcsize("P") == 8
TIMEOUT = 180


@unittest.skipUnless(sys.platform == "win32", "requires Windows")
@unittest.skipUnless(IS_64BIT, "issue #98 reproduces only on 64-bit Python")
class TestIssue98Uia(unittest.TestCase):
    def test_uia_findall_no_access_violation(self):
        with tempfile.TemporaryDirectory() as td:
            work = Path(td)
            ctx = multiprocessing.get_context("spawn")
            process = ctx.Process(target=issue98_child.run, args=(str(work),))
            process.start()
            process.join(timeout=TIMEOUT)
            if process.is_alive():
                process.kill()
                process.join()
                self.fail(
                    f"child timed out after {TIMEOUT}s; "
                    f"report={self._read(work / 'report.json')!r} "
                    f"stderr={self._read(work / 'stderr.txt')!r} "
                    f"fault={self._read(work / 'fault.txt')!r}"
                )
            exitcode = process.exitcode
            report_text = self._read(work / "report.json")
            stderr = self._read(work / "stderr.txt")
            fault = self._read(work / "fault.txt")
            report = json.loads(report_text) if report_text else {}
            summary = (
                f"exitcode={exitcode} "
                f"(NTSTATUS 0x{(exitcode or 0) & 0xFFFFFFFF:08X}) "
                f"report={report!r} stderr={stderr!r} fault={fault!r}"
            )
            print(f"issue98 child: {summary}")
            if exitcode == 0 and report.get("status") == "premise_not_met":
                self.skipTest(f"premise not met: {summary}")
            # CHARACTERIZATION: on the reported environment the child
            # dies with an access violation or logs `Exception ignored`
            # from `tagVARIANT.__del__`.  Once issue #98 is fixed this
            # assertion is expected to pass with exitcode 0 and no
            # `Exception ignored` in stderr; until then a failure here
            # is the reproduction.
            self.assertEqual(exitcode, 0, msg=summary)
            self.assertNotIn("Exception ignored", stderr, msg=summary)
            self.assertEqual(report.get("status"), "completed", msg=summary)
            self.assertEqual(
                report.get("cycles_done"), issue98_child.CYCLES, msg=summary
            )

    @staticmethod
    def _read(path: Path) -> str:
        return (
            path.read_text(encoding="utf-8", errors="replace") if path.exists() else ""
        )


if __name__ == "__main__":
    unittest.main()
