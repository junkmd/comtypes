"""Issue #98: access violations using IUIAutomation on 64-bit Python.

The search runs in a spawned child process so that an access
violation does not take down the test runner.  The child module is
loaded under the top-level name `issue98_child`, not as
`comtypes.test.issue98_child`, so spawning it does not run the
`comtypes` package `__init__` (which would initialize COM as STA)
in the child; COM initialization there mirrors pywinauto.  The child
reports its premises (apartment type, 64-bit explorer shell,
generated constants) to a JSON file.  The WPF scenarios target a
PowerShell process showing a WPF window, started by this test and
killed on cleanup; the child pins `CurrentFrameworkId == "WPF"`.
"""

import importlib.util
import json
import multiprocessing
import os
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import unittest
import unittest.mock
import uuid
from pathlib import Path

IS_64BIT = struct.calcsize("P") == 8
TIMEOUT = 300
EXPECTED_CYCLES = 500
COINIT_MULTITHREADED = 0x0
COINIT_APARTMENTTHREADED = 0x2
# (name, coinit_flags, use_cache, use_descendants, target):
# apartment model x UIA cache on the children scope, plus
# descendants scope without cache, against the explorer shell and
# against a PowerShell WPF window.  Descendants cycles are scaled
# by the child to a target duration, so their cycle count comes
# from the child's report.
SCENARIOS = [
    ("mta_no_cache", COINIT_MULTITHREADED, False, False, "explorer"),
    ("mta_cache", COINIT_MULTITHREADED, True, False, "explorer"),
    ("sta_no_cache", COINIT_APARTMENTTHREADED, False, False, "explorer"),
    ("sta_cache", COINIT_APARTMENTTHREADED, True, False, "explorer"),
    ("mta_descendants", COINIT_MULTITHREADED, False, True, "explorer"),
    ("sta_descendants", COINIT_APARTMENTTHREADED, False, True, "explorer"),
    ("mta_wpf", COINIT_MULTITHREADED, False, True, "wpf"),
    ("sta_wpf", COINIT_APARTMENTTHREADED, False, True, "wpf"),
]
CHILD_PATH = Path(__file__).with_name("issue98_child.py")
# A minimal WPF window with a few controls, shown modally so the
# process stays alive until the test kills it.
WPF_SCRIPT = """
Add-Type -AssemblyName PresentationFramework
$window = New-Object System.Windows.Window
$window.Title = '{title}'
$window.Width = 320
$window.Height = 240
$panel = New-Object System.Windows.Controls.StackPanel
$button = New-Object System.Windows.Controls.Button
$button.Content = 'issue98 button'
$panel.Children.Add($button) | Out-Null
$text = New-Object System.Windows.Controls.TextBox
$text.Text = 'issue98 text'
$panel.Children.Add($text) | Out-Null
$list = New-Object System.Windows.Controls.ListBox
$list.Items.Add('one') | Out-Null
$list.Items.Add('two') | Out-Null
$list.Items.Add('three') | Out-Null
$panel.Children.Add($list) | Out-Null
$check = New-Object System.Windows.Controls.CheckBox
$check.Content = 'issue98 check'
$panel.Children.Add($check) | Out-Null
$window.Content = $panel
$window.ShowDialog() | Out-Null
"""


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
        self._wpf_process = None
        for name, coinit_flags, use_cache, use_descendants, target in SCENARIOS:
            with self.subTest(scenario=name):
                self._run_scenario(
                    child, name, coinit_flags, use_cache, use_descendants, target
                )

    def _wpf_pid(self) -> int:
        """Start (once) the PowerShell WPF window and return its pid.

        The process is killed by a cleanup registered here, so it
        does not outlive the test.  A missing PowerShell or a
        PowerShell that exits before showing the window is a
        premise failure, reported as a skip like the child's own
        premise failures.
        """
        if self._wpf_process is None:
            powershell = shutil.which("powershell.exe") or shutil.which("powershell")
            if powershell is None:
                self.skipTest("premise not met: powershell.exe not found")
            title = f"issue98-wpf-{uuid.uuid4().hex}"
            fd, stderr_path = tempfile.mkstemp(prefix="issue98-wpf-", suffix=".log")
            stderr_file = os.fdopen(fd, "w", encoding="utf-8", errors="replace")
            self.addCleanup(self._remove_wpf_stderr, stderr_file, stderr_path)
            self._wpf_stderr_path = stderr_path
            self._wpf_process = subprocess.Popen(
                [
                    powershell,
                    "-STA",
                    "-NoProfile",
                    "-Command",
                    WPF_SCRIPT.format(title=title),
                ],
                stdout=subprocess.DEVNULL,
                stderr=stderr_file,
            )
            self.addCleanup(self._kill_wpf)
        if self._wpf_process.poll() is not None:
            stderr = Path(self._wpf_stderr_path).read_text(
                encoding="utf-8", errors="replace"
            )
            self.skipTest(
                "premise not met: PowerShell WPF window exited with "
                f"{self._wpf_process.returncode}; stderr={stderr!r}"
            )
        return self._wpf_process.pid

    def _kill_wpf(self):
        if self._wpf_process is not None and self._wpf_process.poll() is None:
            self._wpf_process.kill()
            self._wpf_process.wait(timeout=30)

    @staticmethod
    def _remove_wpf_stderr(stderr_file, stderr_path):
        stderr_file.close()
        Path(stderr_path).unlink(missing_ok=True)

    def _run_scenario(
        self, child, name, coinit_flags, use_cache, use_descendants, target
    ):
        target_pid = self._wpf_pid() if target == "wpf" else 0
        expected_framework_id = "WPF" if target == "wpf" else ""
        with tempfile.TemporaryDirectory() as td:
            work = Path(td)
            started = time.monotonic()
            ctx = multiprocessing.get_context("spawn")
            process = ctx.Process(
                target=child.run,
                args=(
                    str(work),
                    coinit_flags,
                    use_cache,
                    use_descendants,
                    target_pid,
                    expected_framework_id,
                ),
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
