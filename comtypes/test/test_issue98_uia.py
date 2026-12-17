"""Issue #98: access violations using IUIAutomation on 64-bit Python.

The search runs in a spawned child process so that an access
violation does not take down the test runner.  The child module is
loaded under the top-level name `issue98_child`, not as
`comtypes.test.issue98_child`, so spawning it does not run the
`comtypes` package `__init__` (which would initialize COM as STA)
in the child; COM initialization there mirrors pywinauto.  The child
reports its premises (apartment type, 64-bit explorer shell,
generated constants) to a JSON file.
"""

import importlib.util
import json
import multiprocessing
import struct
import sys
import tempfile
import time
import unittest
import unittest.mock
from pathlib import Path

IS_64BIT = struct.calcsize("P") == 8
TIMEOUT = 300
EXPECTED_CYCLES = 500
COINIT_MULTITHREADED = 0x0
COINIT_APARTMENTTHREADED = 0x2
# (name, coinit_flags, use_cache, use_descendants): apartment model
# x UIA cache on the children scope, plus descendants scope without
# cache.  Descendants cycles are scaled by the child to a target
# duration, so their cycle count comes from the child's report.
SCENARIOS = [
    ("mta_no_cache", COINIT_MULTITHREADED, False, False),
    ("mta_cache", COINIT_MULTITHREADED, True, False),
    ("sta_no_cache", COINIT_APARTMENTTHREADED, False, False),
    ("sta_cache", COINIT_APARTMENTTHREADED, True, False),
    ("mta_descendants", COINIT_MULTITHREADED, False, True),
    ("sta_descendants", COINIT_APARTMENTTHREADED, False, True),
]
CHILD_PATH = Path(__file__).with_name("issue98_child.py")


def _load_child(test: unittest.TestCase):
    """Load `issue98_child` as a top-level module for spawning.

    The test directory goes on `sys.path` so the spawn child, which
    inherits `sys.path`, can import it by that top-level name without
    importing the `comtypes` package.  Both `sys.path` and the
    `sys.modules` registration are restored by `unittest.mock.patch`
    cleanups registered on the test case; the patches stay active
    until the child has joined.
    """
    path_patcher = unittest.mock.patch.object(
        sys, "path", [str(CHILD_PATH.parent), *sys.path]
    )
    path_patcher.start()
    test.addCleanup(path_patcher.stop)
    modules_patcher = unittest.mock.patch.dict(sys.modules)
    modules_patcher.start()
    test.addCleanup(modules_patcher.stop)
    spec = importlib.util.spec_from_file_location("issue98_child", CHILD_PATH)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules["issue98_child"] = module
    spec.loader.exec_module(module)
    return module


@unittest.skipUnless(sys.platform == "win32", "requires Windows")
@unittest.skipUnless(IS_64BIT, "issue #98 reproduces only on 64-bit Python")
class TestIssue98Uia(unittest.TestCase):
    def test_uia_findall_no_access_violation(self):
        child = _load_child(self)
        for name, coinit_flags, use_cache, use_descendants in SCENARIOS:
            with self.subTest(scenario=name):
                self._run_scenario(
                    child, name, coinit_flags, use_cache, use_descendants
                )

    def _run_scenario(self, child, name, coinit_flags, use_cache, use_descendants):
        with tempfile.TemporaryDirectory() as td:
            work = Path(td)
            started = time.monotonic()
            ctx = multiprocessing.get_context("spawn")
            process = ctx.Process(
                target=child.run,
                args=(str(work), coinit_flags, use_cache, use_descendants),
            )
            process.start()
            process.join(timeout=TIMEOUT)
            if process.is_alive():
                process.kill()
                process.join()
                self.fail(
                    f"child timed out after {TIMEOUT}s; "
                    f"report={self._read(work / 'report.json')!r} "
                    f"child_stderr={self._read(work / 'stderr.txt')!r} "
                    f"fault={self._read(work / 'fault.txt')!r}"
                )
            elapsed = time.monotonic() - started
            exitcode = process.exitcode
            report_text = self._read(work / "report.json")
            stderr = self._read(work / "stderr.txt")
            fault = self._read(work / "fault.txt")
            report = json.loads(report_text) if report_text else {}
            summary = (
                f"scenario={name} elapsed={elapsed:.1f}s exitcode={exitcode} "
                f"(NTSTATUS 0x{(exitcode or 0) & 0xFFFFFFFF:08X}) "
                f"report={report!r} stderr={stderr!r} fault={fault!r}"
            )
            print(f"issue98 child[{name}]: {summary}")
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
            expected = (
                EXPECTED_CYCLES if not use_descendants else report.get("cycles_total")
            )
            self.assertEqual(report.get("cycles_done"), expected, msg=summary)

    @staticmethod
    def _read(path: Path) -> str:
        return (
            path.read_text(encoding="utf-8", errors="replace") if path.exists() else ""
        )


if __name__ == "__main__":
    unittest.main()
