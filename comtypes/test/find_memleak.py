import gc
import threading
from collections.abc import Callable
from ctypes import (
    POINTER,
    Structure,
    WinDLL,
    WinError,
    byref,
    c_size_t,
    c_void_p,
    pythonapi,
    sizeof,
)
from ctypes import c_ulonglong as ULONGLONG
from ctypes.wintypes import BOOL, DWORD, HANDLE
from typing import TYPE_CHECKING, Any, Literal, Protocol, TypeVar

from comtypes import COMObject, hresult
from comtypes.malloc import IMallocSpy, _CoRegisterMallocSpy, _CoRevokeMallocSpy

if TYPE_CHECKING:
    from _ctypes import _CField
    from ctypes import _Pointer, _SimpleCData

    from comtypes import hints  # type: ignore

    _CIntLikeT = TypeVar("_CIntLikeT", bound=_SimpleCData[int])
    _CIntLikeField = _CField[_CIntLikeT, int, _CIntLikeT | int]

################################################################


class PROCESS_MEMORY_COUNTERS(Structure):
    if TYPE_CHECKING:
        cb: _CIntLikeField[DWORD]
        PageFaultCount: _CIntLikeField[DWORD]
        PeakWorkingSetSize: _CIntLikeField[c_size_t]
        WorkingSetSize: _CIntLikeField[c_size_t]
        QuotaPeakPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaPeakNonPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaNonPagedPoolUsage: _CIntLikeField[c_size_t]
        PagefileUsage: _CIntLikeField[c_size_t]
        PeakPagefileUsage: _CIntLikeField[c_size_t]

    _fields_ = [
        ("cb", DWORD),
        ("PageFaultCount", DWORD),
        ("PeakWorkingSetSize", c_size_t),
        ("WorkingSetSize", c_size_t),
        ("QuotaPeakPagedPoolUsage", c_size_t),
        ("QuotaPagedPoolUsage", c_size_t),
        ("QuotaPeakNonPagedPoolUsage", c_size_t),
        ("QuotaNonPagedPoolUsage", c_size_t),
        ("PagefileUsage", c_size_t),
        ("PeakPagefileUsage", c_size_t),
    ]

    def __init__(self):
        self.cb = sizeof(self)

    def __repr__(self) -> str:
        return (
            f"{type(self).__name__}("
            f"cb={self.cb}, "
            f"PageFaultCount={self.PageFaultCount}, "
            f"PeakWorkingSetSize={self.PeakWorkingSetSize}, "
            f"WorkingSetSize={self.WorkingSetSize}, "
            f"QuotaPeakPagedPoolUsage={self.QuotaPeakPagedPoolUsage}, "
            f"QuotaPagedPoolUsage={self.QuotaPagedPoolUsage}, "
            f"QuotaPeakNonPagedPoolUsage={self.QuotaPeakNonPagedPoolUsage}, "
            f"QuotaNonPagedPoolUsage={self.QuotaNonPagedPoolUsage}, "
            f"PagefileUsage={self.PagefileUsage}, "
            f"PeakPagefileUsage={self.PeakPagefileUsage})"
        )


class PROCESS_MEMORY_COUNTERS_EX(Structure):
    if TYPE_CHECKING:
        cb: _CIntLikeField[DWORD]
        PageFaultCount: _CIntLikeField[DWORD]
        PeakWorkingSetSize: _CIntLikeField[c_size_t]
        WorkingSetSize: _CIntLikeField[c_size_t]
        QuotaPeakPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaPeakNonPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaNonPagedPoolUsage: _CIntLikeField[c_size_t]
        PagefileUsage: _CIntLikeField[c_size_t]
        PeakPagefileUsage: _CIntLikeField[c_size_t]
        PrivateUsage: _CIntLikeField[c_size_t]

    _fields_ = [
        ("cb", DWORD),
        ("PageFaultCount", DWORD),
        ("PeakWorkingSetSize", c_size_t),
        ("WorkingSetSize", c_size_t),
        ("QuotaPeakPagedPoolUsage", c_size_t),
        ("QuotaPagedPoolUsage", c_size_t),
        ("QuotaPeakNonPagedPoolUsage", c_size_t),
        ("QuotaNonPagedPoolUsage", c_size_t),
        ("PagefileUsage", c_size_t),
        ("PeakPagefileUsage", c_size_t),
        ("PrivateUsage", c_size_t),
    ]

    def __init__(self):
        self.cb = sizeof(self)

    def __repr__(self) -> str:
        return (
            f"{type(self).__name__}("
            f"cb={self.cb}, "
            f"PageFaultCount={self.PageFaultCount}, "
            f"PeakWorkingSetSize={self.PeakWorkingSetSize}, "
            f"WorkingSetSize={self.WorkingSetSize}, "
            f"QuotaPeakPagedPoolUsage={self.QuotaPeakPagedPoolUsage}, "
            f"QuotaPagedPoolUsage={self.QuotaPagedPoolUsage}, "
            f"QuotaPeakNonPagedPoolUsage={self.QuotaPeakNonPagedPoolUsage}, "
            f"QuotaNonPagedPoolUsage={self.QuotaNonPagedPoolUsage}, "
            f"PagefileUsage={self.PagefileUsage}, "
            f"PeakPagefileUsage={self.PeakPagefileUsage}, "
            f"PrivateUsage={self.PrivateUsage})"
        )


class PROCESS_MEMORY_COUNTERS_EX2(Structure):
    if TYPE_CHECKING:
        cb: _CIntLikeField[DWORD]
        PageFaultCount: _CIntLikeField[DWORD]
        PeakWorkingSetSize: _CIntLikeField[c_size_t]
        WorkingSetSize: _CIntLikeField[c_size_t]
        QuotaPeakPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaPeakNonPagedPoolUsage: _CIntLikeField[c_size_t]
        QuotaNonPagedPoolUsage: _CIntLikeField[c_size_t]
        PagefileUsage: _CIntLikeField[c_size_t]
        PeakPagefileUsage: _CIntLikeField[c_size_t]
        PrivateUsage: _CIntLikeField[c_size_t]
        PrivateWorkingSetSize: _CIntLikeField[c_size_t]
        SharedCommitUsage: _CIntLikeField[ULONGLONG]

    _fields_ = [
        ("cb", DWORD),
        ("PageFaultCount", DWORD),
        ("PeakWorkingSetSize", c_size_t),
        ("WorkingSetSize", c_size_t),
        ("QuotaPeakPagedPoolUsage", c_size_t),
        ("QuotaPagedPoolUsage", c_size_t),
        ("QuotaPeakNonPagedPoolUsage", c_size_t),
        ("QuotaNonPagedPoolUsage", c_size_t),
        ("PagefileUsage", c_size_t),
        ("PeakPagefileUsage", c_size_t),
        ("PrivateUsage", c_size_t),
        ("PrivateWorkingSetSize", c_size_t),
        ("SharedCommitUsage", ULONGLONG),
    ]

    def __init__(self):
        self.cb = sizeof(self)

    def __repr__(self) -> str:
        return (
            f"{type(self).__name__}("
            f"cb={self.cb}, "
            f"PageFaultCount={self.PageFaultCount}, "
            f"PeakWorkingSetSize={self.PeakWorkingSetSize}, "
            f"WorkingSetSize={self.WorkingSetSize}, "
            f"QuotaPeakPagedPoolUsage={self.QuotaPeakPagedPoolUsage}, "
            f"QuotaPagedPoolUsage={self.QuotaPagedPoolUsage}, "
            f"QuotaPeakNonPagedPoolUsage={self.QuotaPeakNonPagedPoolUsage}, "
            f"QuotaNonPagedPoolUsage={self.QuotaNonPagedPoolUsage}, "
            f"PagefileUsage={self.PagefileUsage}, "
            f"PeakPagefileUsage={self.PeakPagefileUsage}, "
            f"PrivateUsage={self.PrivateUsage}, "
            f"PrivateWorkingSetSize={self.PrivateWorkingSetSize}, "
            f"SharedCommitUsage={self.SharedCommitUsage})"
        )


_psapi = WinDLL("psapi")

_GetProcessMemoryInfo = _psapi.GetProcessMemoryInfo
# Use `c_void_p` to accept any of the `PROCESS_MEMORY_COUNTERS*` structures.
_GetProcessMemoryInfo.argtypes = [HANDLE, c_void_p, DWORD]
_GetProcessMemoryInfo.restype = BOOL

_PMI = (
    PROCESS_MEMORY_COUNTERS_EX2 | PROCESS_MEMORY_COUNTERS_EX | PROCESS_MEMORY_COUNTERS
)
_T_pmi = TypeVar("_T_pmi", bound=_PMI)


def _get_current_pmi(typ: type[_T_pmi]) -> tuple[OSError | None, _T_pmi]:
    pmi = typ()
    # -1 is a pseudo-handle representing the current process.
    issuccess = _GetProcessMemoryInfo(-1, byref(pmi), sizeof(pmi))
    return None if issuccess else WinError(), pmi


def _get_memory_info() -> _PMI:
    """Get process memory info using the most detailed structure available."""
    # Try EX2 first (Windows 10 22H2+ / Windows 11 22H2+)
    err_ex2, pmi_ex2 = _get_current_pmi(PROCESS_MEMORY_COUNTERS_EX2)
    if err_ex2 is None:
        return pmi_ex2
    # Try EX (Windows Vista+)
    err_ex, pmi_ex = _get_current_pmi(PROCESS_MEMORY_COUNTERS_EX)
    if err_ex is None:
        return pmi_ex
    # Fall back to basic
    err, pmi = _get_current_pmi(PROCESS_MEMORY_COUNTERS)
    if err is None:
        return pmi
    # We should use `ExceptionGroup` in Python 3.10+.
    raise err


def get_working_set_size() -> int:
    # Return the working set size (memory used by process)
    pmi = _get_memory_info()
    return pmi.WorkingSetSize


def get_private_usage() -> int:
    """Return the private memory usage (Commit Charge) in bytes.

    This is a better indicator of actual memory leaks than Working Set Size,
    because it represents the total amount of private memory committed for
    the process, regardless of whether pages are currently resident in RAM.
    """
    pmi = _get_memory_info()
    if isinstance(pmi, PROCESS_MEMORY_COUNTERS):
        # Fall back to PagefileUsage for basic structure
        # (same as PrivateUsage on older Windows)
        return pmi.PagefileUsage
    return pmi.PrivateUsage


_PyErr_Fetch = pythonapi.PyErr_Fetch
_PyErr_Fetch.argtypes = [POINTER(c_void_p)] * 3
_PyErr_Fetch.restype = None
_Py_DecRef = pythonapi.Py_DecRef
_Py_DecRef.argtypes = [c_void_p]
_Py_DecRef.restype = None


def _discard_pending_exception() -> bool:
    """Clear a Python exception left pending by the C caller, if any.

    A C caller that has already set an exception (for example pywin32
    cleaning up a ``VARIANT`` after a failed call) can still call the COM
    task allocator, which then calls the spy.  A Python function that
    returns a value while an exception is pending raises ``SystemError``
    in its caller, and the generic ``COMObject`` wrapper would turn that
    into an ``HRESULT`` value that the allocator reads as a pointer or a
    size.  The pending exception surfaces at the first call made with it
    set, so each spy callback wraps its first call in ``try``/``except``
    and thereby clears it; this fetch is a second line of defence for a
    callback that does run with an exception pending.  The discarded
    exception cannot be restored afterwards: restoring it before
    returning would recreate the ``SystemError``, so it is counted in
    ``swallowed_exceptions`` instead.
    """
    exc_type, exc_value, exc_tb = c_void_p(), c_void_p(), c_void_p()
    _PyErr_Fetch(byref(exc_type), byref(exc_value), byref(exc_tb))
    if exc_type.value is None:
        return False
    # `PyErr_Fetch` transfers ownership of the three references.
    for exc in (exc_type, exc_value, exc_tb):
        if exc.value is not None:
            _Py_DecRef(exc.value)
    return True


class BytesTrackingMallocSpy(COMObject):
    """An ``IMallocSpy`` that tracks net COM task allocation bytes.

    The spy is a pass-through: it never changes a size or a pointer, and
    its callbacks never raise.  ``IMallocSpy`` methods do not return an
    ``HRESULT``, so an exception escaping a callback would be converted
    by the ``COMObject`` wrapper into an ``HRESULT`` value that the
    allocator then uses as a pointer or a size.
    """

    _com_interfaces_ = [IMallocSpy]

    def __init__(self):
        super().__init__()
        self._sizes: dict[int, int] = {}  # pointer -> allocated size
        # Sizes requested by `PreAlloc`/`PreRealloc`, waiting for the
        # matching `PostAlloc`/`PostRealloc`.  A stack per thread, because
        # allocations on other threads, and nested allocations on this
        # thread, must not overwrite each other's pending size.  Each entry
        # is (new size, old size, old pointer, old block was spyed).
        self._local = threading.local()
        self._allocated: int = 0  # cumulative allocated bytes
        self._freed: int = 0  # cumulative freed bytes
        self.swallowed_exceptions: int = 0  # pending exceptions discarded
        self.callback_errors: int = 0  # errors in the accounting itself

    def _enter_callback(self) -> None:
        try:
            if _discard_pending_exception():
                self.swallowed_exceptions += 1
        except Exception:
            self.callback_errors += 1

    def _pending_stack(self) -> list[tuple[int, int, int | None, bool]]:
        stack = getattr(self._local, "pending", None)
        if stack is None:
            stack = self._local.pending = []
        return stack

    def _pop_pending(self) -> tuple[int, int, int | None, bool]:
        stack = self._pending_stack()
        if stack:
            return stack.pop()
        return 0, 0, None, False

    def IMallocSpy_PreAlloc(self, this: int, cbRequest: int) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        try:
            self._pending_stack().append((cbRequest, 0, None, False))
        except Exception:
            self.callback_errors += 1
        return cbRequest

    def IMallocSpy_PostAlloc(self, this: int, pActual: int) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        try:
            cbRequest, _, _, _ = self._pop_pending()
            if pActual:
                self._sizes[pActual] = cbRequest
                self._allocated += cbRequest
        except Exception:
            self.callback_errors += 1
        return pActual

    def IMallocSpy_PreFree(self, this: int, pRequest: int, fSpyed: int) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        try:
            if fSpyed and pRequest:
                self._freed += self._sizes.pop(pRequest, 0)
        except Exception:
            self.callback_errors += 1
        return pRequest

    def IMallocSpy_PostFree(self, this: int, fSpyed: int) -> None:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1

    def IMallocSpy_PreRealloc(
        self,
        this: int,
        pRequest: int,
        cbRequest: int,
        ppNewRequest: "_Pointer[c_void_p]",
        fSpyed: int,
    ) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        # `ppNewRequest` is an [out] parameter that `PreRealloc` must write.
        # Write `pRequest` to pass through the original pointer unchanged.
        # (A spy that extends/modifies the allocation would write a different
        # pointer here.)
        # See also https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-imallocspy-prerealloc
        try:
            if ppNewRequest:
                ppNewRequest[0] = pRequest
            old_size = self._sizes.get(pRequest, 0) if fSpyed and pRequest else 0
            self._pending_stack().append((cbRequest, old_size, pRequest, bool(fSpyed)))
        except Exception:
            self.callback_errors += 1
        return cbRequest

    def IMallocSpy_PostRealloc(self, this: int, pActual: int, fSpyed: int) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        try:
            cbRequest, old_size, p_old, old_spyed = self._pop_pending()
            if pActual:
                if old_spyed and p_old:
                    self._sizes.pop(p_old, None)
                    self._freed += old_size
                self._sizes[pActual] = cbRequest
                self._allocated += cbRequest
            elif cbRequest == 0 and old_spyed and p_old:
                # Reallocating to zero bytes frees the old block.
                self._sizes.pop(p_old, None)
                self._freed += old_size
            # Otherwise the realloc failed and the old block is still
            # allocated, so it stays in `_sizes` and nothing is counted.
        except Exception:
            self.callback_errors += 1
        return pActual

    def IMallocSpy_PreGetSize(self, this: int, pRequest: int, fSpyed: int) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        return pRequest

    def IMallocSpy_PostGetSize(self, this: int, cbActual: int, fSpyed: int) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        return cbActual

    def IMallocSpy_PreDidAlloc(self, this: int, pRequest: int, fSpyed: int) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        return pRequest

    def IMallocSpy_PostDidAlloc(
        self, this: int, pRequest: int, fSpyed: int, fActual: int
    ) -> int:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1
        return fActual

    def IMallocSpy_PreHeapMinimize(self, this: int) -> None:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1

    def IMallocSpy_PostHeapMinimize(self, this: int) -> None:
        try:
            self._enter_callback()
        except BaseException:
            # Pending exception from the C caller; see
            # `_discard_pending_exception`.
            self.swallowed_exceptions += 1

    def get_allocated_bytes(self) -> int:
        return self._allocated

    def get_freed_bytes(self) -> int:
        return self._freed

    def get_net_bytes(self) -> int:
        return self._allocated - self._freed


class MemoryUsageDiffDetector(Protocol):
    """Protocol for context managers that track memory usage difference.

    While inside the context manager, `get_diff()` returns the difference
    between the current memory usage.
    """

    def __enter__(self) -> "hints.Self": ...

    def __exit__(self, exc_type, exc_val, exc_tb) -> None: ...

    def get_diff(self) -> int: ...


class ProcessMemoryDiffDetector:
    def __init__(self, get_memory_func: Callable[[], int]):
        self._get_memory_func = get_memory_func

    def __enter__(self) -> "ProcessMemoryDiffDetector":
        # Measure baseline
        self._baseline = self._get_memory_func()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None: ...

    def get_diff(self) -> int:
        return self._get_memory_func() - self._baseline


# The spy currently registered with COM, if any.  Only one spy can be
# registered in a process, and a spy whose tracked blocks are still
# outstanding cannot be revoked (see `ComAllocationDiffDetector.__exit__`),
# so the detector keeps and reuses that spy instead of registering a new
# one for every measurement.
_shared_spy: BytesTrackingMallocSpy | None = None
_shared_depth = 0  # nested detectors sharing `_shared_spy`
_shared_lock = threading.Lock()


class ComAllocationDiffDetector:
    """Measure net COM task allocation bytes with an ``IMallocSpy``.

    ``get_diff()`` is relative to the net bytes when the detector was
    entered, so blocks leaked by an earlier measurement do not count
    towards a later one.
    """

    def __init__(self):
        self._spy: BytesTrackingMallocSpy | None = None
        self._baseline = 0

    def __enter__(self) -> "ComAllocationDiffDetector":
        global _shared_spy, _shared_depth
        with _shared_lock:
            if _shared_spy is None:
                spy = BytesTrackingMallocSpy()
                _CoRegisterMallocSpy(spy)
                _shared_spy = spy
            elif _shared_depth == 0:
                # A previous measurement left this spy registered with a
                # revoke pending.  If its outstanding blocks have since
                # been freed, COM completed the revoke on its own and a
                # fresh spy can be registered; if registering fails with
                # `CO_E_OBJISREG`, the old spy is still the registered one
                # and this measurement reuses it.
                spy = BytesTrackingMallocSpy()
                try:
                    _CoRegisterMallocSpy(spy)
                except OSError as e:
                    if e.winerror != hresult.CO_E_OBJISREG:
                        raise
                else:
                    _shared_spy = spy
            self._spy = _shared_spy
            _shared_depth += 1
            self._baseline = self._spy.get_net_bytes()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        global _shared_spy, _shared_depth
        with _shared_lock:
            _shared_depth -= 1
            if _shared_depth > 0:
                return
            # Release Python objects that own tracked blocks, so that only
            # blocks with no owner (leaks, or blocks retained by COM
            # itself) are still outstanding.
            gc.collect()
            try:
                # `CoRevokeMallocSpy` fails with `E_ACCESSDENIED` while any
                # memory block the spy tracked has not been freed yet, and
                # notes internally that a revoke is pending: when the
                # outstanding blocks are freed, the revoke completes on its
                # own.  Freeing the outstanding blocks here instead would
                # be unsafe, because the spy cannot tell a leaked block
                # from one that a live object or COM itself still owns;
                # freeing the latter is a use-after-free or double-free.
                _CoRevokeMallocSpy()
            except OSError as e:
                if e.winerror == hresult.E_ACCESSDENIED:
                    # The spy stays registered until the outstanding
                    # blocks are freed.  Keep it as the shared spy so the
                    # next measurement reuses it with a fresh baseline,
                    # instead of failing to register a new spy.  The leak
                    # itself is reported through `get_diff()`, so exiting
                    # must not raise here.
                    return
                if e.winerror != hresult.CO_E_OBJNOTREG:
                    raise
                # The pending revoke already completed when the last
                # outstanding block was freed.
            _shared_spy = None

    def get_diff(self) -> int:
        assert self._spy is not None
        return self._spy.get_net_bytes() - self._baseline


def create_memdiff_detector(
    target: Literal["working_set", "private_usage", "mallocspy"],
) -> MemoryUsageDiffDetector:
    if target == "working_set":
        return ProcessMemoryDiffDetector(get_working_set_size)
    elif target == "private_usage":
        return ProcessMemoryDiffDetector(get_private_usage)
    elif target == "mallocspy":
        return ComAllocationDiffDetector()
    raise TypeError(f"Unknown target: {target!r}")


LOOPS = 10, 1000


def find_memleak(
    func: Callable[[], Any],
    loops: tuple[int, int] = LOOPS,
    target: Literal["working_set", "private_usage", "mallocspy"] = "working_set",
) -> int:
    """Detect memory leaks by measuring memory usage before and after repeated
    calls.

    Args:
        func: Callable to test for memory leaks.
        loops: Tuple of (outer_loops, inner_loops) for warmup and measurement
               phases.
        target: Method to use for leak detection:
            - 'working_set': Use WorkingSetSize (physical RAM pages) - default
            - 'private_usage': Use PrivateUsage (Commit Charge)
            - 'mallocspy': Use IMallocSpy to track COM allocations

    Returns:
        The increase in memory usage in bytes (0 if no increase or decrease).
        For 'mallocspy', returns the net allocated bytes (allocated - freed).

    Note:
        PrivateUsage (Commit Charge) is more reliable than WorkingSetSize for
        detecting actual memory leaks because:
          - Measures all committed private memory regardless of residency
          - Indicates directly unreleased allocations
    """
    # call 'func' several times, so that memory consumption
    # stabilizes:
    for j in range(loops[0]):
        for k in range(loops[1]):
            func()
    gc.collect()
    gc.collect()
    gc.collect()
    # call 'func' several times, recording the difference in
    # memory consumption before and after the call.  Repeat this a
    # few times, and return a list containing the memory
    # consumption differences.
    with create_memdiff_detector(target) as d:
        # Measurement phase
        for j in range(loops[0]):
            for k in range(loops[1]):
                func()
        gc.collect()
        gc.collect()
        gc.collect()
        # Sometimes the process size did decrease, we do not report leaks
        # in this case:
        return max(d.get_diff(), 0)
