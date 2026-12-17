"""Child script for the issue #98 UIA reproduction.

The parent loads this module under the top-level name
`issue98_child` (not `comtypes.test.issue98_child`) and spawns it, so
no package `__init__` initializes COM first in the child.  Like
pywinauto, the child probes `CoInitializeEx` / `CoUninitialize()`,
then sets `sys.coinit_flags` before importing `comtypes`, so the
import itself initializes the thread with the scenario's apartment
model (MTA or STA).  The cache scenarios use a UIA cache request
(`CreateCacheRequest` / `FindAllBuildCache` / `Cached*` reads);
pywinauto's own `cache_enable` only caches attributes on the Python
side and still searches with `FindAll`, so this exercises the UIA
cache path rather than pywinauto's exact shape.  The descendants
scenarios first take the explorer elements from the root's children,
then search each with `FindAll(TreeScope_Descendants, true
condition)`, like pywinauto's `element.descendants()`.  The WPF
scenarios instead target a PowerShell process showing a WPF window
(started by the parent test); the window element must report
`CurrentFrameworkId == "WPF"` or the premise is not met.
"""

import ctypes
import faulthandler
import gc
import json
import sys
import time
import traceback
from ctypes import wintypes
from pathlib import Path
from typing import Any

CYCLES = 500
# Descendants cycles read every descendant element, so the cycle
# count is scaled after the first cycle to keep the scenario near
# this many seconds, within [MIN_DESCENDANTS_CYCLES, CYCLES].
DESCENDANTS_TARGET_SECONDS = 30.0
MIN_DESCENDANTS_CYCLES = 20
COINIT_MULTITHREADED = 0x0
COINIT_APARTMENTTHREADED = 0x2
# Expected CoGetApartmentType results per coinit flags: MTA, or
# STA / MAINSTA for an apartment-threaded main thread.
EXPECTED_APTTYPES = {
    COINIT_MULTITHREADED: {1},
    COINIT_APARTMENTTHREADED: {0, 3},
}
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
# How long to wait for an externally started target window (the WPF
# PowerShell process) to appear in the root's children.
TARGET_WAIT_SECONDS = 30.0


class Reporter:
    """Writes the premise report to a JSON file, flushing each update."""

    def __init__(self, path: Path) -> None:
        self.path = path
        self.data: dict[str, Any] = {"status": "running", "cycles_done": 0}

    def update(self, **kw: Any) -> None:
        self.data.update(kw)
        self.path.write_text(
            json.dumps(self.data, indent=2, sort_keys=True), encoding="utf-8"
        )


def _apartment_type() -> dict[str, int]:
    ole32 = ctypes.WinDLL("ole32")
    apttype = wintypes.DWORD()
    qualifier = wintypes.DWORD()
    hr = ole32.CoGetApartmentType(ctypes.byref(apttype), ctypes.byref(qualifier))
    return {
        "hresult": hr & 0xFFFFFFFF,
        "apttype": apttype.value,
        "qualifier": qualifier.value,
    }


def _probe(reporter: Reporter, coinit_flags: int) -> bool:
    """Probe COM initialization like pywinauto, before importing comtypes.

    The script process starts uninitialized.  Probe with
    `CoInitializeEx(coinit_flags)` / `CoUninitialize()`, then set
    `sys.coinit_flags` so importing `comtypes` performs the real
    initialization with the same apartment model.
    """
    ole32 = ctypes.WinDLL("ole32")
    before = _apartment_type()
    probe_hr = ole32.CoInitializeEx(None, coinit_flags)
    probe_apartment = _apartment_type()
    if probe_hr >= 0:
        ole32.CoUninitialize()
    after_probe = _apartment_type()
    sys.coinit_flags = coinit_flags  # type: ignore[attr-defined]
    reporter.update(
        coinit_flags=coinit_flags,
        apartment_before_probe=before,
        probe_hresult=probe_hr & 0xFFFFFFFF,
        apartment_during_probe=probe_apartment,
        apartment_after_probe=after_probe,
    )
    return (
        probe_hr >= 0
        and probe_apartment["apttype"] in EXPECTED_APTTYPES[coinit_flags]
        and before["hresult"] != 0
    )


def _explorer_premise(reporter: Reporter) -> int | None:
    """Return the shell (explorer.exe) pid, or None if premise fails."""
    user32 = ctypes.WinDLL("user32")
    kernel32 = ctypes.WinDLL("kernel32")
    hwnd = user32.GetShellWindow()
    pid = wintypes.DWORD()
    if hwnd:
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    reporter.update(shell_hwnd=hwnd, explorer_pid=pid.value)
    if not hwnd or not pid.value:
        return None
    handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid.value)
    if not handle:
        reporter.update(open_process_error=ctypes.get_last_error())
        return None
    try:
        size = wintypes.DWORD(1024)
        buf = ctypes.create_unicode_buffer(size.value)
        ok = kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size))
        image_name = Path(buf.value).name if ok else None
        wow64 = wintypes.BOOL()
        wow_ok = kernel32.IsWow64Process(handle, ctypes.byref(wow64))
        reporter.update(
            explorer_image=image_name,
            explorer_is_wow64=bool(wow64.value) if wow_ok else None,
        )
        if image_name is None or image_name.lower() != "explorer.exe":
            return None
        if not wow_ok or wow64.value:
            # A 32-bit (WOW64) shell does not meet the 64-bit premise.
            return None
        return pid.value
    finally:
        kernel32.CloseHandle(handle)


def _constant(module: Any, name: str) -> dict[str, Any]:
    present = hasattr(module, name)
    return {"present": present, "value": getattr(module, name) if present else None}


def run(
    workdir: str,
    coinit_flags: int,
    use_cache: bool,
    use_descendants: bool,
    target_pid: int = 0,
    expected_framework_id: str = "",
) -> None:
    """Run the UIA search cycles and record premise and progress."""
    work = Path(workdir)
    stderr_file = (work / "stderr.txt").open("w", encoding="utf-8", buffering=1)
    sys.stderr = stderr_file
    fault_file = (work / "fault.txt").open("w", encoding="utf-8")
    faulthandler.enable(file=fault_file)
    reporter = Reporter(work / "report.json")
    reporter.update(
        status="running",
        cycles_total=CYCLES,
        use_cache=use_cache,
        use_descendants=use_descendants,
        target_pid=target_pid,
        expected_framework_id=expected_framework_id,
    )
    started = time.monotonic()
    try:
        if not _probe(reporter, coinit_flags):
            reporter.update(status="premise_not_met", reason="COM probe failed")
            return
        # Make sure the repository root (derived from `__file__`) is on
        # `sys.path` so `comtypes` resolves to this checkout.
        root = str(Path(__file__).resolve().parents[2])
        if root not in sys.path:
            sys.path.insert(0, root)
        import comtypes
        import comtypes.client

        apartment = _apartment_type()
        reporter.update(apartment_after_import=apartment)
        if apartment["apttype"] not in EXPECTED_APTTYPES[coinit_flags]:
            reporter.update(
                status="premise_not_met",
                reason="comtypes import initialized a different apartment",
            )
            return
        if target_pid:
            pid = target_pid
        else:
            explorer_pid = _explorer_premise(reporter)
            if explorer_pid is None:
                reporter.update(
                    status="premise_not_met", reason="no 64-bit explorer shell"
                )
                return
            pid = explorer_pid

        uia_dll = comtypes.client.GetModule("UIAutomationCore.dll")
        from comtypes.gen import UIAutomationClient as client

        constants = {
            "TreeScope_Children": {
                "uia_dll": _constant(uia_dll, "TreeScope_Children"),
                "client": _constant(client, "TreeScope_Children"),
            },
            "UIA_ProcessIdPropertyId": {
                "uia_dll": _constant(uia_dll, "UIA_ProcessIdPropertyId"),
                "client": _constant(client, "UIA_ProcessIdPropertyId"),
            },
            "UIA_NamePropertyId": {
                "uia_dll": _constant(uia_dll, "UIA_NamePropertyId"),
                "client": _constant(client, "UIA_NamePropertyId"),
            },
            "TreeScope_Descendants": {
                "uia_dll": _constant(uia_dll, "TreeScope_Descendants"),
                "client": _constant(client, "TreeScope_Descendants"),
            },
        }
        reporter.update(constants=constants)
        scope = constants["TreeScope_Children"]["uia_dll"]["value"]
        descendants_scope = constants["TreeScope_Descendants"]["uia_dll"]["value"]
        propid = constants["UIA_ProcessIdPropertyId"]["client"]["value"]
        name_propid = constants["UIA_NamePropertyId"]["client"]["value"]
        if (
            scope is None
            or propid is None
            or (use_cache and name_propid is None)
            or (use_descendants and descendants_scope is None)
        ):
            reporter.update(
                status="premise_not_met", reason="generated constant missing"
            )
            return

        iuia = comtypes.CoCreateInstance(
            client.CUIAutomation().IPersist_GetClassID(),
            interface=client.IUIAutomation,
            clsctx=comtypes.CLSCTX_INPROC_SERVER,
        )
        root = iuia.GetRootElement()
        cache_request = None
        if use_cache:
            try:
                cache_request = iuia.CreateCacheRequest()
                cache_request.AddProperty(name_propid)
                cache_request.AddProperty(propid)
            except AttributeError:
                reporter.update(
                    status="premise_not_met",
                    reason="cache request API missing on generated module",
                )
                return
        true_cond = None
        if use_descendants:
            try:
                true_cond = iuia.CreateTrueCondition()
            except AttributeError:
                reporter.update(
                    status="premise_not_met",
                    reason="CreateTrueCondition missing on generated module",
                )
                return
        if target_pid:
            # The parent started the target (a PowerShell WPF window)
            # just before spawning this child; wait for its window to
            # appear, then pin the framework premise.
            wait_started = time.monotonic()
            framework_ids: list[str] = []
            while True:
                cond = iuia.CreatePropertyCondition(propid, pid)
                array = root.FindAll(scope, cond)
                if array.Length:
                    try:
                        framework_ids = [
                            array.GetElement(n).CurrentFrameworkId
                            for n in range(array.Length)
                        ]
                    except AttributeError:
                        reporter.update(
                            status="premise_not_met",
                            reason="CurrentFrameworkId missing on generated module",
                        )
                        return
                    break
                del array, cond
                if time.monotonic() - wait_started > TARGET_WAIT_SECONDS:
                    reporter.update(
                        status="premise_not_met",
                        reason="target window did not appear in root children",
                        target_wait_seconds=time.monotonic() - wait_started,
                    )
                    return
                time.sleep(0.5)
            reporter.update(
                framework_ids=framework_ids,
                target_wait_seconds=time.monotonic() - wait_started,
            )
            del array, cond
            gc.collect()
            if expected_framework_id and expected_framework_id not in framework_ids:
                reporter.update(
                    status="premise_not_met",
                    reason="target window is not the expected framework",
                )
                return
        cycles_total = CYCLES
        cycle = 0
        while cycle < cycles_total:
            cycle += 1
            cycle_started = time.monotonic()
            reporter.update(cycle=cycle)
            cond = iuia.CreatePropertyCondition(propid, pid)
            if cache_request is None:
                array = root.FindAll(scope, cond)
            else:
                array = root.FindAllBuildCache(scope, cond, cache_request)
            length = array.Length
            read = 0
            descendants_read = 0
            for n in range(length):
                element = array.GetElement(n)
                if cache_request is None:
                    _ = element.CurrentName
                    _ = element.CurrentProcessId
                else:
                    _ = element.CachedName
                    _ = element.CachedProcessId
                read += 1
                if true_cond is not None:
                    descendants = element.FindAll(descendants_scope, true_cond)
                    for m in range(descendants.Length):
                        descendant = descendants.GetElement(m)
                        _ = descendant.CurrentName
                        _ = descendant.CurrentProcessId
                        descendants_read += 1
                        del descendant
                    del descendants
                del element
            reporter.update(
                cycles_done=cycle,
                findall_length=length,
                elements_read=read,
                descendants_read=descendants_read,
            )
            del array, cond
            gc.collect()
            if length == 0:
                reporter.update(
                    status="premise_not_met",
                    reason="target not in root children",
                )
                return
            if use_descendants and cycle == 1:
                # Scale the cycle count to the measured first cycle
                # so the scenario stays near the target duration.
                first_seconds = time.monotonic() - cycle_started
                scaled = int(DESCENDANTS_TARGET_SECONDS / max(first_seconds, 1e-9))
                cycles_total = max(MIN_DESCENDANTS_CYCLES, min(CYCLES, scaled))
                reporter.update(
                    cycles_total=cycles_total,
                    first_cycle_seconds=first_seconds,
                    cycles_adjusted=cycles_total != CYCLES,
                )
        reporter.update(status="completed", elapsed_seconds=time.monotonic() - started)
    except BaseException:
        reporter.update(status="error", traceback=traceback.format_exc())
        raise
    finally:
        stderr_file.flush()
