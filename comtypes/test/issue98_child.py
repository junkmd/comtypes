"""Child process for the issue #98 UIA reproduction (spawn target).

This module must not import `comtypes` at the top level.  The child
sets `sys.coinit_flags` and re-initializes COM as MTA before importing
`comtypes.client`, mirroring the pywinauto runtime condition.
"""

import ctypes
import faulthandler
import gc
import json
import sys
import traceback
from ctypes import wintypes
from pathlib import Path
from typing import Any

CYCLES = 20
COINIT_MULTITHREADED = 0x0
APTTYPE_STA = 0
APTTYPE_MTA = 1
APTTYPE_MAINSTA = 3
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000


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


def _init_mta(reporter: Reporter) -> bool:
    """Ensure the child thread is in an MTA, reporting before/after."""
    sys.coinit_flags = COINIT_MULTITHREADED  # type: ignore[attr-defined]
    before = _apartment_type()
    reporter.update(coinit_flags=COINIT_MULTITHREADED, apartment_before=before)
    if before["apttype"] == APTTYPE_MTA and before["hresult"] == 0:
        reporter.update(apartment_after=before)
        return True
    if before["apttype"] not in (APTTYPE_STA, APTTYPE_MAINSTA):
        return False
    # Importing this module through the `comtypes.test` package already
    # initialized COM as STA.  Undo that one initialization and redo it
    # as MTA so the UIA calls run under the pywinauto condition.  The
    # initialization count stays balanced for the atexit handler.
    ole32 = ctypes.WinDLL("ole32")
    ole32.CoUninitialize()
    hr = ole32.CoInitializeEx(None, COINIT_MULTITHREADED)
    after = _apartment_type()
    reporter.update(coinit_hresult=hr & 0xFFFFFFFF, apartment_after=after)
    return hr >= 0 and after["apttype"] == APTTYPE_MTA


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


def run(workdir: str) -> None:
    """Run the UIA search cycles and record premise and progress."""
    work = Path(workdir)
    stderr_file = (work / "stderr.txt").open("w", encoding="utf-8", buffering=1)
    sys.stderr = stderr_file
    fault_file = (work / "fault.txt").open("w", encoding="utf-8")
    faulthandler.enable(file=fault_file)
    reporter = Reporter(work / "report.json")
    reporter.update(status="running")
    try:
        if not _init_mta(reporter):
            reporter.update(status="premise_not_met", reason="not MTA")
            return
        pid = _explorer_premise(reporter)
        if pid is None:
            reporter.update(status="premise_not_met", reason="no 64-bit explorer shell")
            return

        import comtypes
        import comtypes.client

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
        }
        reporter.update(constants=constants)
        scope = constants["TreeScope_Children"]["uia_dll"]["value"]
        propid = constants["UIA_ProcessIdPropertyId"]["client"]["value"]
        if scope is None or propid is None:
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
        for cycle in range(1, CYCLES + 1):
            reporter.update(cycle=cycle)
            cond = iuia.CreatePropertyCondition(propid, pid)
            array = root.FindAll(scope, cond)
            length = array.Length
            read = 0
            for n in range(length):
                element = array.GetElement(n)
                _ = element.CurrentName
                _ = element.CurrentProcessId
                read += 1
                del element
            reporter.update(
                cycles_done=cycle, findall_length=length, elements_read=read
            )
            del array, cond
            gc.collect()
            if length == 0:
                reporter.update(
                    status="premise_not_met",
                    reason="explorer not in root children",
                )
                return
        reporter.update(status="completed")
    except BaseException:
        reporter.update(status="error", traceback=traceback.format_exc())
        raise
    finally:
        stderr_file.flush()
