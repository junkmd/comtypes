"""Process monitoring for out-of-proc COM servers.

This module provides functionality to track and monitor COM server processes
that are launched by comtypes (via CoCreateInstance/Ex) or attached to
(via GetActiveObject). It uses the Windows Debug API (L2) to observe
process creation, exceptions, and termination.
"""

import ctypes
import sys
import threading
from ctypes import wintypes
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Dict, List, Optional

# ======================================================================
# Windows structures and constants
# ======================================================================

# Process creation flags
DEBUG_ONLY_THIS_PROCESS = 0x00000002
DEBUG_PROCESS = 0x00000001
CREATE_SUSPENDED = 0x00000004
CREATE_NEW_CONSOLE = 0x00000010

# Debug event codes
EXCEPTION_DEBUG_EVENT = 1
CREATE_THREAD_DEBUG_EVENT = 2
CREATE_PROCESS_DEBUG_EVENT = 3
EXIT_THREAD_DEBUG_EVENT = 4
EXIT_PROCESS_DEBUG_EVENT = 5
LOAD_DLL_DEBUG_EVENT = 6
UNLOAD_DLL_DEBUG_EVENT = 7
OUTPUT_DEBUG_STRING_EVENT = 8
RIP_EVENT = 9

# Continue status
DBG_CONTINUE = 0x00010002
DBG_EXCEPTION_NOT_HANDLED = 0x80010001

# Exception codes
EXCEPTION_BREAKPOINT = 0x80000003
EXCEPTION_WX86_BREAKPOINT = 0x4000001F
EXCEPTION_ACCESS_VIOLATION = 0xC0000005
EXCEPTION_ILLEGAL_INSTRUCTION = 0xC000001D
EXCEPTION_STACK_OVERFLOW = 0xC00000FD
CPP_EXCEPTION = 0xE06D7363
RPC_E_DISCONNECTED = 0x80010108
RPC_S_SERVER_UNAVAILABLE = 0x800706BA

# Process access rights
PROCESS_ALL_ACCESS = 0x001F0FFF
PROCESS_QUERY_INFORMATION = 0x0400
PROCESS_VM_READ = 0x0010
SYNCHRONIZE = 0x00100000

# Thread access rights
THREAD_ALL_ACCESS = 0x001F03FF

# Wait constants
INFINITE = 0xFFFFFFFF
WAIT_OBJECT_0 = 0
WAIT_TIMEOUT = 0x00000102

# ======================================================================
# Windows structures
# ======================================================================


class EXCEPTION_RECORD(ctypes.Structure):
    """Exception record structure."""

    pass


EXCEPTION_RECORD._fields_ = [
    ("ExceptionCode", wintypes.DWORD),
    ("ExceptionFlags", wintypes.DWORD),
    ("ExceptionRecord", ctypes.POINTER(EXCEPTION_RECORD)),
    ("ExceptionAddress", ctypes.c_void_p),
    ("NumberParameters", wintypes.DWORD),
    ("ExceptionInformation", ctypes.c_ulonglong * 15),
]


class EXCEPTION_DEBUG_INFO(ctypes.Structure):
    _fields_ = [
        ("ExceptionRecord", EXCEPTION_RECORD),
        ("dwFirstChance", wintypes.DWORD),
    ]


class CREATE_PROCESS_DEBUG_INFO(ctypes.Structure):
    _fields_ = [
        ("hFile", wintypes.HANDLE),
        ("hProcess", wintypes.HANDLE),
        ("hThread", wintypes.HANDLE),
        ("lpBaseOfImage", ctypes.c_void_p),
        ("dwDebugInfoFileOffset", wintypes.DWORD),
        ("nDebugInfoSize", wintypes.DWORD),
        ("lpThreadLocalBase", ctypes.c_void_p),
        ("lpStartAddress", ctypes.c_void_p),
        ("lpImageName", wintypes.LPVOID),
        ("fUnicode", wintypes.WORD),
    ]


class EXIT_PROCESS_DEBUG_INFO(ctypes.Structure):
    _fields_ = [
        ("dwExitCode", wintypes.DWORD),
    ]


class LOAD_DLL_DEBUG_INFO(ctypes.Structure):
    _fields_ = [
        ("hFile", wintypes.HANDLE),
        ("lpBaseOfDll", ctypes.c_void_p),
        ("dwDebugInfoFileOffset", wintypes.DWORD),
        ("nDebugInfoSize", wintypes.DWORD),
        ("lpImageName", wintypes.LPVOID),
        ("fUnicode", wintypes.WORD),
    ]


class DEBUG_EVENT_UNION(ctypes.Union):
    _fields_ = [
        ("Exception", EXCEPTION_DEBUG_INFO),
        ("CreateProcessInfo", CREATE_PROCESS_DEBUG_INFO),
        ("ExitProcess", EXIT_PROCESS_DEBUG_INFO),
        ("LoadDll", LOAD_DLL_DEBUG_INFO),
    ]


class DEBUG_EVENT(ctypes.Structure):
    _fields_ = [
        ("dwDebugEventCode", wintypes.DWORD),
        ("dwProcessId", wintypes.DWORD),
        ("dwThreadId", wintypes.DWORD),
        ("u", DEBUG_EVENT_UNION),
    ]


class STARTUPINFOW(ctypes.Structure):
    _fields_ = [
        ("cb", wintypes.DWORD),
        ("lpReserved", wintypes.LPWSTR),
        ("lpDesktop", wintypes.LPWSTR),
        ("lpTitle", wintypes.LPWSTR),
        ("dwX", wintypes.DWORD),
        ("dwY", wintypes.DWORD),
        ("dwXSize", wintypes.DWORD),
        ("dwYSize", wintypes.DWORD),
        ("dwXCountChars", wintypes.DWORD),
        ("dwYCountChars", wintypes.DWORD),
        ("dwFillAttribute", wintypes.DWORD),
        ("dwFlags", wintypes.DWORD),
        ("wShowWindow", wintypes.WORD),
        ("cbReserved2", wintypes.WORD),
        ("lpReserved2", ctypes.POINTER(ctypes.c_byte)),
        ("hStdInput", wintypes.HANDLE),
        ("hStdOutput", wintypes.HANDLE),
        ("hStdError", wintypes.HANDLE),
    ]


class PROCESS_INFORMATION(ctypes.Structure):
    _fields_ = [
        ("hProcess", wintypes.HANDLE),
        ("hThread", wintypes.HANDLE),
        ("dwProcessId", wintypes.DWORD),
        ("dwThreadId", wintypes.DWORD),
    ]


# ======================================================================
# Data classes
# ======================================================================


@dataclass
class ProcessInfo:
    """Information about a tracked COM server process."""

    pid: int
    image_name: str = ""
    command_line: str = ""
    start_time: datetime = field(default_factory=datetime.now)
    end_time: Optional[datetime] = None
    exit_code: Optional[int] = None
    is_debugged: bool = False
    debugger_thread_id: Optional[int] = None
    exceptions: List[Dict[str, Any]] = field(default_factory=list)
    _handle: Optional[wintypes.HANDLE] = None
    _thread_handle: Optional[wintypes.HANDLE] = None

    @property
    def is_running(self) -> bool:
        """Check if the process is still running."""
        return self.end_time is None

    @property
    def duration(self) -> Optional[float]:
        """Get process duration in seconds."""
        if self.end_time:
            return (self.end_time - self.start_time).total_seconds()
        return (datetime.now() - self.start_time).total_seconds()

    def add_exception(self, exc_info: Dict[str, Any]) -> None:
        """Add an exception record."""
        self.exceptions.append(exc_info)

    def __repr__(self) -> str:
        status = "running" if self.is_running else f"exited({self.exit_code})"
        return f"ProcessInfo(pid={self.pid}, image={self.image_name}, {status})"


# ======================================================================
# Exception name mapping
# ======================================================================

EXCEPTION_NAMES = {
    EXCEPTION_BREAKPOINT: "STATUS_BREAKPOINT",
    EXCEPTION_WX86_BREAKPOINT: "STATUS_WX86_BREAKPOINT",
    EXCEPTION_ACCESS_VIOLATION: "STATUS_ACCESS_VIOLATION",
    EXCEPTION_ILLEGAL_INSTRUCTION: "STATUS_ILLEGAL_INSTRUCTION",
    EXCEPTION_STACK_OVERFLOW: "STATUS_STACK_OVERFLOW",
    CPP_EXCEPTION: "C++_EXCEPTION",
    RPC_E_DISCONNECTED: "RPC_E_DISCONNECTED",
    RPC_S_SERVER_UNAVAILABLE: "RPC_S_SERVER_UNAVAILABLE",
}


def get_exception_name(code: int) -> str:
    """Get human-readable name for exception code."""
    return EXCEPTION_NAMES.get(code, f"0x{code:08X}")


# ======================================================================
# ComServerProcessMonitor
# ======================================================================


class ComServerProcessMonitor:
    """Monitors out-of-proc COM server processes using Windows Debug API.

    This class can:
    1. Launch a COM server under the debugger (DEBUG_ONLY_THIS_PROCESS)
    2. Attach to an existing process (DebugActiveProcess)
    3. Track process lifetime, exceptions, and exit codes
    4. Provide a thread-safe interface for querying process information
    """

    def __init__(self):
        self._processes: Dict[int, ProcessInfo] = {}
        self._lock = threading.RLock()
        self._debug_thread: Optional[threading.Thread] = None
        self._stop_event = threading.Event()
        self._kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        self._setup_kernel32()

    def _setup_kernel32(self) -> None:
        """Setup kernel32 function signatures."""
        k = self._kernel32

        # CreateProcessW
        k.CreateProcessW.argtypes = [
            wintypes.LPCWSTR,  # lpApplicationName
            wintypes.LPWSTR,  # lpCommandLine
            ctypes.c_void_p,  # lpProcessAttributes
            ctypes.c_void_p,  # lpThreadAttributes
            wintypes.BOOL,  # bInheritHandles
            wintypes.DWORD,  # dwCreationFlags
            ctypes.c_void_p,  # lpEnvironment
            wintypes.LPCWSTR,  # lpCurrentDirectory
            ctypes.POINTER(STARTUPINFOW),  # lpStartupInfo
            ctypes.POINTER(PROCESS_INFORMATION),  # lpProcessInformation
        ]
        k.CreateProcessW.restype = wintypes.BOOL

        # WaitForDebugEvent
        k.WaitForDebugEvent.argtypes = [
            ctypes.POINTER(DEBUG_EVENT),
            wintypes.DWORD,
        ]
        k.WaitForDebugEvent.restype = wintypes.BOOL

        # ContinueDebugEvent
        k.ContinueDebugEvent.argtypes = [
            wintypes.DWORD,  # dwProcessId
            wintypes.DWORD,  # dwThreadId
            wintypes.DWORD,  # dwContinueStatus
        ]
        k.ContinueDebugEvent.restype = wintypes.BOOL

        # DebugActiveProcess
        k.DebugActiveProcess.argtypes = [wintypes.DWORD]
        k.DebugActiveProcess.restype = wintypes.BOOL

        # DebugActiveProcessStop
        k.DebugActiveProcessStop.argtypes = [wintypes.DWORD]
        k.DebugActiveProcessStop.restype = wintypes.BOOL

        # OpenProcess
        k.OpenProcess.argtypes = [
            wintypes.DWORD,  # dwDesiredAccess
            wintypes.BOOL,  # bInheritHandle
            wintypes.DWORD,  # dwProcessId
        ]
        k.OpenProcess.restype = wintypes.HANDLE

        # CloseHandle
        k.CloseHandle.argtypes = [wintypes.HANDLE]
        k.CloseHandle.restype = wintypes.BOOL

        # GetExitCodeProcess
        k.GetExitCodeProcess.argtypes = [
            wintypes.HANDLE,
            ctypes.POINTER(wintypes.DWORD),
        ]
        k.GetExitCodeProcess.restype = wintypes.BOOL

        # WaitForSingleObject
        k.WaitForSingleObject.argtypes = [
            wintypes.HANDLE,
            wintypes.DWORD,
        ]
        k.WaitForSingleObject.restype = wintypes.DWORD

        # TerminateProcess
        k.TerminateProcess.argtypes = [
            wintypes.HANDLE,
            wintypes.UINT,
        ]
        k.TerminateProcess.restype = wintypes.BOOL

        # GetModuleFileNameExW (from psapi)
        try:
            self._psapi = ctypes.WinDLL("psapi", use_last_error=True)
            self._psapi.GetModuleFileNameExW.argtypes = [
                wintypes.HANDLE,
                wintypes.HMODULE,
                wintypes.LPWSTR,
                wintypes.DWORD,
            ]
            self._psapi.GetModuleFileNameExW.restype = wintypes.DWORD
        except OSError:
            self._psapi = None

        # GetModuleHandleExW
        k.GetModuleHandleExW.argtypes = [
            wintypes.DWORD,
            wintypes.LPCWSTR,
            ctypes.POINTER(wintypes.HMODULE),
        ]
        k.GetModuleHandleExW.restype = wintypes.BOOL

        # GetModuleFileNameW
        k.GetModuleFileNameW.argtypes = [
            wintypes.HMODULE,
            wintypes.LPWSTR,
            wintypes.DWORD,
        ]
        k.GetModuleFileNameW.restype = wintypes.DWORD

    def _get_process_image_name(self, hprocess: wintypes.HANDLE) -> str:
        """Get the image name (executable path) for a process handle."""
        if self._psapi:
            buf = ctypes.create_unicode_buffer(1024)
            result = self._psapi.GetModuleFileNameExW(hprocess, None, buf, 1024)
            if result > 0:
                return buf.value

        # Fallback: try to get from process handle via kernel32
        # This is less reliable for other processes
        return ""

    def _get_module_name_from_address(
        self, hprocess: wintypes.HANDLE, address: int
    ) -> str:
        """Get module name for an address in the target process."""
        # Note: This is complex for remote processes. For now, return address.
        # A full implementation would need SymInitialize/SymFromAddr.
        return f"0x{address:x}"

    def launch_server(
        self,
        command_line: str,
        clsid: Optional[str] = None,
        progid: Optional[str] = None,
        creation_flags: int = DEBUG_ONLY_THIS_PROCESS,
    ) -> int:
        """Launch a COM server process under the debugger.

        Args:
            command_line: Full command line to execute (e.g., "Server.exe /Automation")
            clsid: Optional CLSID for tracking
            progid: Optional ProgID for tracking
            creation_flags: Process creation flags (default: DEBUG_ONLY_THIS_PROCESS)

        Returns:
            PID of the launched process

        Raises:
            ctypes.WinError: If process creation fails
        """
        si = STARTUPINFOW()
        si.cb = ctypes.sizeof(STARTUPINFOW)
        pi = PROCESS_INFORMATION()

        cmdline_buf = ctypes.create_unicode_buffer(command_line)

        if not self._kernel32.CreateProcessW(
            None,  # lpApplicationName
            cmdline_buf,  # lpCommandLine
            None,  # lpProcessAttributes
            None,  # lpThreadAttributes
            False,  # bInheritHandles
            creation_flags,  # dwCreationFlags
            None,  # lpEnvironment
            None,  # lpCurrentDirectory
            ctypes.byref(si),
            ctypes.byref(pi),
        ):
            err = ctypes.get_last_error()
            raise ctypes.WinError(err)

        pid = pi.dwProcessId

        # Create ProcessInfo
        info = ProcessInfo(
            pid=pid,
            command_line=command_line,
            is_debugged=True,
            _handle=pi.hProcess,
            _thread_handle=pi.hThread,
        )

        # Get image name
        info.image_name = self._get_process_image_name(pi.hProcess)

        with self._lock:
            self._processes[pid] = info

        # Start debug thread if not running
        self._ensure_debug_thread()

        print(
            f"[ComServerProcessMonitor] Launched server PID={pid} ({command_line})",
            file=sys.stderr,
        )
        return pid

    def attach_to_process(self, pid: int) -> bool:
        """Attach to an existing process as a debugger.

        Args:
            pid: Process ID to attach to

        Returns:
            True if attachment succeeded, False otherwise
        """
        if not self._kernel32.DebugActiveProcess(pid):
            err = ctypes.get_last_error()
            print(
                f"[ComServerProcessMonitor] DebugActiveProcess failed for PID={pid}: {err}",
                file=sys.stderr,
            )
            return False

        # Open process handle for querying
        hprocess = self._kernel32.OpenProcess(
            PROCESS_QUERY_INFORMATION | PROCESS_VM_READ | SYNCHRONIZE,
            False,
            pid,
        )

        info = ProcessInfo(
            pid=pid,
            is_debugged=True,
            _handle=hprocess if hprocess else None,
        )

        if hprocess:
            info.image_name = self._get_process_image_name(hprocess)

        with self._lock:
            self._processes[pid] = info

        self._ensure_debug_thread()

        print(f"[ComServerProcessMonitor] Attached to PID={pid}", file=sys.stderr)
        return True

    def detach_from_process(self, pid: int) -> bool:
        """Detach from a process being debugged.

        Args:
            pid: Process ID to detach from

        Returns:
            True if detachment succeeded, False otherwise
        """
        if not self._kernel32.DebugActiveProcessStop(pid):
            err = ctypes.get_last_error()
            print(
                f"[ComServerProcessMonitor] DebugActiveProcessStop failed for PID={pid}: {err}",
                file=sys.stderr,
            )
            return False

        with self._lock:
            if pid in self._processes:
                info = self._processes[pid]
                info.is_debugged = False
                if info._handle:
                    self._kernel32.CloseHandle(info._handle)
                    info._handle = None
                if info._thread_handle:
                    self._kernel32.CloseHandle(info._thread_handle)
                    info._thread_handle = None

        print(f"[ComServerProcessMonitor] Detached from PID={pid}", file=sys.stderr)
        return True

    def _ensure_debug_thread(self) -> None:
        """Ensure the debug event loop thread is running."""
        with self._lock:
            if self._debug_thread is None or not self._debug_thread.is_alive():
                self._stop_event.clear()
                self._debug_thread = threading.Thread(
                    target=self._debug_event_loop,
                    name="ComServerProcessMonitor-DebugLoop",
                    daemon=True,
                )
                self._debug_thread.start()

    def _debug_event_loop(self) -> None:
        """Main debug event loop - runs in a separate thread."""
        event = DEBUG_EVENT()

        while not self._stop_event.is_set():
            # Wait for debug event with timeout to allow checking stop_event
            if not self._kernel32.WaitForDebugEvent(
                ctypes.byref(event), 100
            ):  # 100ms timeout
                err = ctypes.get_last_error()
                if err == 0x102:  # WAIT_TIMEOUT
                    continue
                if err == 0x57:  # ERROR_INVALID_PARAMETER - no debuggee
                    break
                print(
                    f"[ComServerProcessMonitor] WaitForDebugEvent failed: {err}",
                    file=sys.stderr,
                )
                continue

            pid = event.dwProcessId
            tid = event.dwThreadId
            code = event.dwDebugEventCode

            with self._lock:
                info = self._processes.get(pid)

            if info is None:
                # Unknown process, just continue
                self._kernel32.ContinueDebugEvent(pid, tid, DBG_EXCEPTION_NOT_HANDLED)
                continue

            continue_status = DBG_CONTINUE

            if code == CREATE_PROCESS_DEBUG_EVENT:
                # Process creation - we already have the info from launch_server
                # But we can update handles here if needed
                create_info = event.u.CreateProcessInfo
                if info._handle is None:
                    info._handle = create_info.hProcess
                if info._thread_handle is None:
                    info._thread_handle = create_info.hThread
                if not info.image_name and create_info.lpImageName:
                    # Image name is in the debug event
                    pass  # Would need to read from target process memory

            elif code == EXIT_PROCESS_DEBUG_EVENT:
                exit_info = event.u.ExitProcess
                exit_code = exit_info.dwExitCode
                info.end_time = datetime.now()
                info.exit_code = exit_code
                info.is_debugged = False

                # Close handles
                if info._handle:
                    self._kernel32.CloseHandle(info._handle)
                    info._handle = None
                if info._thread_handle:
                    self._kernel32.CloseHandle(info._thread_handle)
                    info._thread_handle = None

                print(
                    f"[ComServerProcessMonitor] Process PID={pid} exited with code {exit_code}",
                    file=sys.stderr,
                )

            elif code == EXCEPTION_DEBUG_EVENT:
                exc_info = event.u.Exception
                exc_record = exc_record = exc_info.ExceptionRecord
                exc_code = exc_record.ExceptionCode
                first_chance = exc_info.dwFirstChance == 1
                exc_address = exc_record.ExceptionAddress

                # Skip initial breakpoint
                if (
                    exc_code in (EXCEPTION_BREAKPOINT, EXCEPTION_WX86_BREAKPOINT)
                    and first_chance
                ):
                    continue_status = DBG_EXCEPTION_NOT_HANDLED
                else:
                    # Record exception
                    exc_data = {
                        "code": exc_code,
                        "name": get_exception_name(exc_code),
                        "first_chance": first_chance,
                        "address": exc_address,
                        "thread_id": tid,
                        "timestamp": datetime.now().isoformat(),
                        "module": self._get_module_name_from_address(
                            info._handle or 0, exc_address
                        ),
                    }
                    info.add_exception(exc_data)
                    continue_status = DBG_EXCEPTION_NOT_HANDLED

            elif code == LOAD_DLL_DEBUG_EVENT:
                # Could track loaded modules here
                pass

            # Continue the debug event
            self._kernel32.ContinueDebugEvent(pid, tid, continue_status)

    def get_process_info(self, pid: int) -> Optional[ProcessInfo]:
        """Get information about a tracked process.

        Args:
            pid: Process ID

        Returns:
            ProcessInfo if tracked, None otherwise
        """
        with self._lock:
            return self._processes.get(pid)

    def get_all_processes(self) -> List[ProcessInfo]:
        """Get all tracked processes."""
        with self._lock:
            return list(self._processes.values())

    def wait_for_exit(self, pid: int, timeout: Optional[float] = None) -> Optional[int]:
        """Wait for a process to exit.

        Args:
            pid: Process ID
            timeout: Timeout in seconds (None = infinite)

        Returns:
            Exit code if process exited, None if timeout
        """
        info = self.get_process_info(pid)
        if info is None:
            return None

        if info._handle is None:
            # Not debugged or handle closed, try to open
            hprocess = self._kernel32.OpenProcess(
                SYNCHRONIZE | PROCESS_QUERY_INFORMATION, False, pid
            )
            if not hprocess:
                return None
            try:
                return self._wait_on_handle(hprocess, timeout)
            finally:
                self._kernel32.CloseHandle(hprocess)

        return self._wait_on_handle(info._handle, timeout)

    def _wait_on_handle(
        self, handle: wintypes.HANDLE, timeout: Optional[float]
    ) -> Optional[int]:
        """Wait on a process handle."""
        if timeout is None:
            wait_time = INFINITE
        else:
            wait_time = int(timeout * 1000)  # Convert to milliseconds

        result = self._kernel32.WaitForSingleObject(handle, wait_time)
        if result == WAIT_OBJECT_0:
            # Process exited, get exit code
            exit_code = wintypes.DWORD()
            if self._kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                return exit_code.value
        elif result == WAIT_TIMEOUT:
            return None
        return None

    def terminate(self, pid: int, exit_code: int = 1) -> bool:
        """Terminate a process.

        Args:
            pid: Process ID
            exit_code: Exit code to use

        Returns:
            True if termination succeeded, False otherwise
        """
        info = self.get_process_info(pid)
        if info is None:
            return False

        hprocess = info._handle
        if hprocess is None:
            # Try to open with terminate access
            hprocess = self._kernel32.OpenProcess(PROCESS_ALL_ACCESS, False, pid)
            if not hprocess:
                return False
            close_after = True
        else:
            close_after = False

        try:
            result = self._kernel32.TerminateProcess(hprocess, exit_code)
            return result != 0
        finally:
            if close_after:
                self._kernel32.CloseHandle(hprocess)

    def stop_monitoring(self) -> None:
        """Stop the debug event loop and clean up."""
        self._stop_event.set()
        if self._debug_thread and self._debug_thread.is_alive():
            self._debug_thread.join(timeout=5.0)

        with self._lock:
            for info in self._processes.values():
                if info._handle:
                    self._kernel32.CloseHandle(info._handle)
                    info._handle = None
                if info._thread_handle:
                    self._kernel32.CloseHandle(info._thread_handle)
                    info._thread_handle = None
            self._processes.clear()

    def __enter__(self) -> "ComServerProcessMonitor":
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self.stop_monitoring()


# ======================================================================
# Global monitor instance
# ======================================================================

_global_monitor: Optional[ComServerProcessMonitor] = None
_global_monitor_lock = threading.Lock()


def get_global_monitor() -> ComServerProcessMonitor:
    """Get or create the global process monitor instance."""
    global _global_monitor
    with _global_monitor_lock:
        if _global_monitor is None:
            _global_monitor = ComServerProcessMonitor()
        return _global_monitor


def set_global_monitor(monitor: Optional[ComServerProcessMonitor]) -> None:
    """Set the global process monitor instance (for testing)."""
    global _global_monitor
    with _global_monitor_lock:
        if _global_monitor is not None:
            _global_monitor.stop_monitoring()
        _global_monitor = monitor


# ======================================================================
# TrackedComObject wrapper
# ======================================================================


class TrackedComObject:
    """Wrapper for a COM object that tracks its server process.

    This class delegates all attribute access to the wrapped COM object
    while providing access to server process information.
    """

    def __init__(
        self,
        com_obj: Any,
        pid: int,
        monitor: Optional[ComServerProcessMonitor] = None,
        clsid: Optional[str] = None,
        progid: Optional[str] = None,
    ):
        self._obj = com_obj
        self._pid = pid
        self._monitor = monitor or get_global_monitor()
        self._clsid = clsid
        self._progid = progid

    @property
    def server_pid(self) -> int:
        """Get the server process ID."""
        return self._pid

    @property
    def server_info(self) -> Optional[ProcessInfo]:
        """Get the server process information."""
        return self._monitor.get_process_info(self._pid)

    @property
    def clsid(self) -> Optional[str]:
        """Get the CLSID if known."""
        return self._clsid

    @property
    def progid(self) -> Optional[str]:
        """Get the ProgID if known."""
        return self._progid

    def wait_server_exit(self, timeout: Optional[float] = None) -> Optional[int]:
        """Wait for the server process to exit.

        Args:
            timeout: Timeout in seconds (None = infinite)

        Returns:
            Exit code if process exited, None if timeout
        """
        return self._monitor.wait_for_exit(self._pid, timeout)

    def kill_server(self, force: bool = True, exit_code: int = 1) -> bool:
        """Terminate the server process.

        Args:
            force: If True, use TerminateProcess. If False, try graceful shutdown.
            exit_code: Exit code to use when forcing termination

        Returns:
            True if termination succeeded, False otherwise
        """
        if force:
            return self._monitor.terminate(self._pid, exit_code)
        else:
            # For graceful shutdown, we'd need to call a COM method
            # This is server-specific, so just return False for now
            return False

    def is_server_running(self) -> bool:
        """Check if the server process is still running."""
        info = self.server_info
        return info is not None and info.is_running

    def get_server_exceptions(self) -> List[Dict[str, Any]]:
        """Get exceptions recorded for the server process."""
        info = self.server_info
        if info:
            return info.exceptions
        return []

    def __getattr__(self, name: str) -> Any:
        """Delegate attribute access to the wrapped COM object."""
        return getattr(self._obj, name)

    def __repr__(self) -> str:
        info = self.server_info
        status = "running" if (info and info.is_running) else "stopped"
        return f"TrackedComObject(pid={self._pid}, {status}, clsid={self._clsid}, progid={self._progid})"


# ======================================================================
# High-level API functions
# ======================================================================


def CreateObjectWithTracking(
    progid: str,
    clsid: Optional[str] = None,
    interface: Any = None,
    clsctx: Optional[int] = None,
    machine: Optional[str] = None,
    dynamic: bool = False,
    pServerInfo: Any = None,
    monitor: Optional[ComServerProcessMonitor] = None,
) -> TrackedComObject:
    """Create a COM object with process tracking.

    This function creates a COM object using the standard comtypes.CreateObject
    and wraps it in a TrackedComObject that monitors the server process.

    Note: For local out-of-proc servers, the server process is typically launched
    by the SCM (Service Control Manager), not directly by this function. To track
    the server process, you would need to either:
    1. Launch the server manually with launch_server() first, then connect
    2. Use GetActiveObjectWithTracking() to attach to an existing server

    Args:
        progid: ProgID or CLSID string
        clsid: Optional CLSID (if different from progid)
        interface: Interface to request
        clsctx: Class context flags
        machine: Remote machine name
        dynamic: Use dynamic dispatch
        pServerInfo: COSERVERINFO structure for remote creation
        monitor: Process monitor to use (default: global monitor)

    Returns:
        TrackedComObject wrapping the created COM object
    """
    from comtypes import GUID
    from comtypes.client import CreateObject

    # Create the COM object
    obj = CreateObject(
        progid,
        clsctx=clsctx,
        machine=machine,
        interface=interface,
        dynamic=dynamic,
        pServerInfo=pServerInfo,
    )

    # Try to determine the server PID
    # For local servers launched by SCM, this is non-trivial
    # We'll use 0 as a placeholder - real implementation would need
    # to query the SCM or use other methods
    pid = 0

    # If clsid not provided, try to get it from progid
    if clsid is None:
        try:
            clsid = str(GUID.from_progid(progid))
        except Exception:
            pass

    monitor = monitor or get_global_monitor()
    return TrackedComObject(obj, pid, monitor, clsid=clsid, progid=progid)


def GetActiveObjectWithTracking(
    progid: str,
    monitor: Optional[ComServerProcessMonitor] = None,
) -> TrackedComObject:
    """Get an existing COM object with process tracking.

    This attaches to the server process using DebugActiveProcess.

    Args:
        progid: ProgID of the running object
        monitor: Process monitor to use (default: global monitor)

    Returns:
        TrackedComObject wrapping the existing COM object

    Raises:
        COMError: If the object is not running
        OSError: If debug attach fails
    """
    from comtypes import GUID
    from comtypes.client import GetActiveObject

    obj = GetActiveObject(progid)

    # Try to get the server PID
    # This is complex - for now we use 0 as placeholder
    pid = 0

    clsid = str(GUID.from_progid(progid))

    monitor = monitor or get_global_monitor()

    # Try to attach to the process if we can determine the PID
    # This would require additional logic to find the server process

    return TrackedComObject(obj, pid, monitor, clsid=clsid, progid=progid)


# ======================================================================
# Self-test
# ======================================================================

if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="ComServerProcessMonitor self-test")
    parser.add_argument("--launch", help="Command line to launch and monitor")
    parser.add_argument("--attach", type=int, help="PID to attach to")
    parser.add_argument(
        "--wait", type=float, default=30.0, help="Wait timeout in seconds"
    )
    args = parser.parse_args()

    monitor = ComServerProcessMonitor()

    try:
        if args.launch:
            print(f"Launching: {args.launch}")
            pid = monitor.launch_server(args.launch)
            print(f"Launched PID={pid}")
            exit_code = monitor.wait_for_exit(pid, args.wait)
            print(f"Process exited with code: {exit_code}")
            info = monitor.get_process_info(pid)
            if info:
                print(f"Exceptions recorded: {len(info.exceptions)}")
                for exc in info.exceptions:
                    print(
                        f"  {exc['name']} (0x{exc['code']:08X}) first_chance={exc['first_chance']}"
                    )

        elif args.attach:
            print(f"Attaching to PID={args.attach}")
            if monitor.attach_to_process(args.attach):
                print("Attached successfully")
                exit_code = monitor.wait_for_exit(args.attach, args.wait)
                print(f"Process exited with code: {exit_code}")
            else:
                print("Attach failed")
        else:
            print("No action specified. Use --launch or --attach")

    finally:
        monitor.stop_monitoring()
