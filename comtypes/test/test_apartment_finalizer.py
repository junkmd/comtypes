"""Tests for finalizers running in another apartment.

Ownership inventory priority 7 (items 8-4/8-3): a wrapper records neither
the apartment in which its ``Release`` obligation must be discharged nor
whether discharging it there is possible.  ``__del__`` runs on whichever
thread drops the last reference, so an STA object's wrapper dropped on an
MTA thread, an uninitialized thread, another STA thread, or after
``CoUninitialize`` calls ``Release`` from the wrong place.  ``Release``
returns a reference count, not an ``HRESULT``, so a failure such as
``RPC_E_WRONG_THREAD`` (see ``test_git.py``, where a direct method call
from an MTA thread raises it) would not surface as an exception in
``__del__``; the obligation could silently go undischarged.

Measured on Windows CI (2026-12-11): for ``Paint.Picture``, whose
pointer is a proxy, the obligation is in fact discharged in every case
above, including the uninitialized thread, with no crash.  The
cross-apartment tests below are therefore invariant tests, not
characterization.  A direct pointer to an in-process object is the
remaining case: no marshaling intervenes, so ``Release`` and, at zero,
the destructor run wherever the last wrapper is dropped.  The
COMObject tests below pin that execution location as
CHARACTERIZATION.  The [out] record case also remains
CHARACTERIZATION, because it depends on ``outrec_lifetime_impl``.

Every CHARACTERIZATION assertion message states what to check when the
test starts failing: whether the new behaviour is the intended one (for
example a fix landed, or ``outrec_lifetime_impl`` was merged), in which
case the test should be rewritten as an invariant test, rather than
blindly updating the pinned value.

No ``gc.collect()`` is used: the wrappers here form no cycles, so
CPython reference counting destroys them deterministically on the thread
that drops the last reference.  The cyclic-GC route to the same problem
is deliberately not covered, to keep the CI cost of this file small.
"""

import os
import sys
import threading
import time
import unittest as ut
from ctypes import (
    POINTER,
    Structure,
    WinDLL,
    addressof,
    byref,
    c_long,
    c_size_t,
    c_void_p,
    cast,
)
from ctypes.wintypes import BOOL, DWORD, HANDLE, MSG

import comtypes
from comtypes import GUID, COMObject, IUnknown
from comtypes.automation import VARIANT
from comtypes.messageloop import (
    PM_REMOVE,
    DispatchMessage,
    PeekMessage,
    TranslateMessage,
)
from comtypes.persist import IPersistFile

_user32 = WinDLL("user32")
# https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-msgwaitformultipleobjects
MsgWaitForMultipleObjects = _user32.MsgWaitForMultipleObjects
MsgWaitForMultipleObjects.restype = DWORD
MsgWaitForMultipleObjects.argtypes = [
    DWORD,  # nCount
    POINTER(HANDLE),  # pHandles
    BOOL,  # bWaitAll
    DWORD,  # dwMilliseconds
    DWORD,  # dwWakeMask
]
QS_ALLINPUT = 0x04FF  # All message types including SendMessage

# Same STA-only object as test_git.py; created on the main STA thread, its
# reference count is observable through balanced AddRef/Release pairs.
CLSID_PaintPicture = GUID.from_progid("Paint.Picture")


def _characterization_msg(scenario: str, pinned: str, ideal: str) -> str:
    return (
        f"CHARACTERIZATION (apartment-crossing finalizer, {scenario}): "
        f"current behaviour is pinned as {pinned}. The behaviour a user "
        f"treating the wrapper as a plain Python object would expect is "
        f"{ideal}. If this test starts failing, do not just update the "
        "pinned value: first check whether the new behaviour is the "
        "intended one (a fix for cross-apartment finalizers landed, or "
        "outrec_lifetime_impl was merged and changed the record "
        "finalizer's behaviour). If it is intended, rewrite this test as "
        "an invariant test asserting the expected behaviour; if it is "
        "not, the failure is a regression or a wrong prediction in this "
        "draft, and the pinned value needs re-measuring on Windows."
    )


def _pump_until(event: threading.Event, timeout: float = 10.0) -> None:
    # The main thread is an STA; pumping while the worker thread drops the
    # wrapper prevents a deadlock if the Release is marshaled back here.
    deadline = time.monotonic() + timeout
    msg = MSG()
    while not event.is_set():
        if time.monotonic() > deadline:
            raise TimeoutError("worker thread did not finish dropping")
        MsgWaitForMultipleObjects(0, None, False, 10, QS_ALLINPUT)
        while PeekMessage(byref(msg), 0, 0, 0, PM_REMOVE):
            TranslateMessage(byref(msg))
            DispatchMessage(byref(msg))


def _drop_in_thread(holder: list, scenario: str, info: dict | None = None) -> None:
    """Drop ``holder[0]`` (its last reference) on a worker thread.

    ``scenario`` selects the worker thread's COM state at drop time:
    ``mta``, ``other_sta``, ``uninitialized``, or
    ``after_couninitialize``.  If ``info`` is given, the worker thread's
    ident is recorded in it before the drop.
    """
    done = threading.Event()
    errors: list[BaseException] = []

    def work() -> None:
        if info is not None:
            info["worker_ident"] = threading.get_ident()
            info["worker_tid"] = WinDLL("kernel32").GetCurrentThreadId()
        try:
            if scenario == "mta":
                comtypes.CoInitializeEx(comtypes.COINIT_MULTITHREADED)
                try:
                    holder[0] = None
                finally:
                    comtypes.CoUninitialize()
            elif scenario == "other_sta":
                comtypes.CoInitializeEx(comtypes.COINIT_APARTMENTTHREADED)
                try:
                    holder[0] = None
                finally:
                    comtypes.CoUninitialize()
            elif scenario == "after_couninitialize":
                comtypes.CoInitializeEx(comtypes.COINIT_APARTMENTTHREADED)
                comtypes.CoUninitialize()
                holder[0] = None
            elif scenario == "uninitialized":
                holder[0] = None
            else:  # pragma: no cover - guard against typos in this file
                raise ValueError(scenario)
        except BaseException as e:  # re-raised on the main thread
            errors.append(e)
        finally:
            done.set()

    thread = threading.Thread(target=work)
    thread.start()
    _pump_until(done)
    thread.join(timeout=10)
    if thread.is_alive():
        raise TimeoutError("worker thread did not join")
    if errors:
        raise errors[0]


def _refcount(pf: IPersistFile) -> int:
    # Balanced pair on the owning (main STA) thread; the Release return
    # value is the count after the pair, i.e. the current count.
    pf.AddRef()
    return pf.Release()


class TestCrossApartmentRelease(ut.TestCase):
    def _create_with_second_wrapper(self):
        pf = comtypes.CoCreateInstance(CLSID_PaintPicture, interface=IPersistFile)
        self.assertEqual(_refcount(pf), 1)
        # QueryInterface returns a second owning wrapper for the same
        # object; dropping it is the obligation under test, while `pf`
        # stays on the main STA thread as the probe.
        second = pf.QueryInterface(IPersistFile)
        self.assertEqual(_refcount(pf), 2)
        return pf, second

    def _cleanup_leaked(self, pf: IPersistFile, count: int) -> None:
        # If the cross-apartment drop did not discharge the obligation,
        # discharge it here, in the owning apartment, so a failure of
        # these tests does not leak into the rest of the suite.  `pf`'s
        # own obligation is discharged by its __del__ at scope exit.
        # This runs before the assertion, so cleanup is correct whether
        # the invariant held or the behaviour has changed.
        for _ in range(max(0, count - 1)):
            pf.Release()

    def test_drop_in_same_apartment_releases(self):
        # The straight ball: dropping the second wrapper where it was
        # acquired discharges exactly one reference.
        pf, second = self._create_with_second_wrapper()
        del second
        self.assertEqual(_refcount(pf), 1)

    def _check_cross_apartment(self, scenario: str) -> None:
        pf, second = self._create_with_second_wrapper()
        holder = [second]
        del second
        _drop_in_thread(holder, scenario)
        count = _refcount(pf)
        self._cleanup_leaked(pf, count)
        # Invariant, measured on Windows CI: the proxy's Release
        # discharges the obligation even from the wrong apartment.
        # If this starts failing, the obligation has begun to leak
        # silently (Release's error is returned as a count, not
        # raised); that is a regression to investigate, not a value
        # to re-pin without checking.
        self.assertEqual(count, 1)

    def test_drop_in_mta_thread(self):
        self._check_cross_apartment("mta")

    def test_drop_in_other_sta_thread(self):
        self._check_cross_apartment("other_sta")

    def test_drop_in_uninitialized_thread(self):
        self._check_cross_apartment("uninitialized")

    def test_drop_after_couninitialize(self):
        self._check_cross_apartment("after_couninitialize")

    def test_variant_drop_in_mta_thread(self):
        # Recursive case: VariantClear on VT_UNKNOWN releases the
        # interface pointer it holds, so dropping the VARIANT in another
        # apartment inherits the same problem one level down.
        pf, second = self._create_with_second_wrapper()
        unk = second.QueryInterface(IUnknown)
        del second
        var = VARIANT(unk)  # CopyComPointer AddRefs: count 3
        del unk  # count 2, owned by pf and by the VARIANT
        self.assertEqual(_refcount(pf), 2)
        holder = [var]
        del var
        _drop_in_thread(holder, "mta")
        count = _refcount(pf)
        self._cleanup_leaked(pf, count)
        # Invariant, measured on Windows CI: VariantClear's recursive
        # Release discharges the reference from the MTA thread.
        self.assertEqual(count, 1)


_ole32 = WinDLL("ole32")  # not OleDLL: that raises on failed HRESULTs
_CoGetApartmentType = _ole32.CoGetApartmentType
_CoGetApartmentType.argtypes = [POINTER(DWORD), POINTER(DWORD)]
# Raw HRESULT, not ctypes' HRESULT restype: on an uninitialized thread
# this returns CO_E_NOTINITIALIZED, and that value is the measurement,
# not an exception to raise inside _final_release_.
_CoGetApartmentType.restype = c_long

CO_E_NOTINITIALIZED = -2147221008  # 0x800401F0


def _apartment_type_raw() -> tuple[int, int]:
    typ, qualifier = DWORD(), DWORD()
    hr = _CoGetApartmentType(byref(typ), byref(qualifier))
    return hr, typ.value


class _ThreadRecordingObject(COMObject):
    """COMObject recording where Release and _final_release_ run.

    Records go to an external list so they stay readable after the
    object reaches its terminal state (refcount zero, _com_pointers_
    cleared); the test keeps the Python object alive for that.
    """

    _com_interfaces_ = [IUnknown]

    def __init__(self, records: list) -> None:
        self._records = records

    def IUnknown_Release(self, this):
        result = super().IUnknown_Release(this)
        self._records.append(("release", threading.get_ident(), result))
        return result

    def _final_release_(self) -> None:
        hr, apt = _apartment_type_raw()
        self._records.append(("final", threading.get_ident(), hr, apt))


class TestDirectPointerFinalizer(ut.TestCase):
    """Direct pointer to an in-process object: where does it run?

    Unlike the Paint.Picture proxy above, a QueryInterface wrapper for
    a COMObject is a direct vtable pointer, so dropping it calls the
    object's Release on the dropping thread with no marshaling.  These
    tests pin where Release and _final_release_ execute.  They do not
    by themselves prove harm: COMObject's refcount is interlocked and
    Python code runs under the GIL, so the risk is user
    _final_release_ code touching STA-affine resources, or a native
    STA object, from the wrong thread.
    """

    def _check_final_release_thread(self, scenario: str) -> None:
        records: list = []
        obj = _ThreadRecordingObject(records)
        wrapper = obj.QueryInterface(IUnknown)
        records.clear()  # ignore QueryInterface's AddRef-side noise
        holder = [wrapper]
        del wrapper
        info: dict = {}
        _drop_in_thread(holder, scenario, info)
        finals = [r for r in records if r[0] == "final"]
        self.assertEqual(len(finals), 1, msg=f"records: {records!r}")
        _, ident, hr, _apt = finals[0]
        self.assertEqual(
            ident,
            info["worker_ident"],
            msg=_characterization_msg(
                f"direct pointer dropped in {scenario} thread",
                "_final_release_ running on the dropping thread, not "
                "the main STA thread that created the object",
                "_final_release_ running in the owning apartment "
                "regardless of which thread drops the last wrapper",
            ),
        )
        self.assertNotEqual(ident, threading.get_ident())
        if scenario in ("uninitialized", "after_couninitialize"):
            # _final_release_ ran with COM uninitialized on that
            # thread: any COM API it called would have failed.
            self.assertEqual(hr, CO_E_NOTINITIALIZED)
        else:
            self.assertEqual(hr, 0)

    def test_final_release_in_mta_thread(self):
        self._check_final_release_thread("mta")

    def test_final_release_in_other_sta_thread(self):
        self._check_final_release_thread("other_sta")

    def test_final_release_in_uninitialized_thread(self):
        self._check_final_release_thread("uninitialized")

    def test_final_release_after_couninitialize(self):
        self._check_final_release_thread("after_couninitialize")

    def test_final_release_in_same_apartment(self):
        # The straight ball: dropping where it was acquired runs
        # _final_release_ on the main thread, with COM initialized.
        records: list = []
        obj = _ThreadRecordingObject(records)
        wrapper = obj.QueryInterface(IUnknown)
        records.clear()
        del wrapper
        finals = [r for r in records if r[0] == "final"]
        self.assertEqual(len(finals), 1, msg=f"records: {records!r}")
        _, ident, hr, _apt = finals[0]
        self.assertEqual(ident, threading.get_ident())
        self.assertEqual(hr, 0)

    def test_nonfinal_release_in_mta_thread(self):
        # Release execution and destructor execution are separate:
        # dropping a non-last wrapper in the MTA runs Release there,
        # but _final_release_ waits for the last wrapper, dropped
        # here on the main thread.
        records: list = []
        obj = _ThreadRecordingObject(records)
        hold = obj.QueryInterface(IUnknown)
        second = obj.QueryInterface(IUnknown)
        records.clear()
        holder = [second]
        del second
        info: dict = {}
        _drop_in_thread(holder, "mta", info)
        releases = [r for r in records if r[0] == "release"]
        self.assertEqual(
            [(ident, result) for _, ident, result in releases],
            [(info["worker_ident"], 1)],
            msg=f"records: {records!r}",
        )
        self.assertEqual([r for r in records if r[0] == "final"], [])
        del hold
        finals = [r for r in records if r[0] == "final"]
        self.assertEqual(len(finals), 1, msg=f"records: {records!r}")
        self.assertEqual(finals[0][1], threading.get_ident())


class _StaSentinelRecord(Structure):
    _fields_ = [
        ("ctor_thread_id", DWORD),
        ("dtor_thread_id", DWORD),
        ("dtor_apartment_hr", c_long),
        ("dtor_apartment_type", DWORD),
        ("destroy_window_ok", BOOL),
        ("destroy_window_error", DWORD),
        ("live_count", c_long),
        ("hwnd", c_size_t),
    ]


def _load_sta_sentinel():
    # Built by the CppTestSrv Makefile alongside server.exe; absent in
    # a checkout that has not built the native test server.
    dll_path = os.path.join(
        os.path.dirname(__file__),
        "..",
        "..",
        "source",
        "CppTestSrv",
        "sta_sentinel_x64.dll" if sys.maxsize > 2**32 else "sta_sentinel_x86.dll",
    )
    if not os.path.exists(dll_path):
        return None
    dll = WinDLL(os.path.abspath(dll_path))
    dll.StaSentinelReset.argtypes = []
    dll.StaSentinelReset.restype = None
    dll.StaSentinelGetLastRecord.argtypes = [POINTER(_StaSentinelRecord)]
    dll.StaSentinelGetLastRecord.restype = None
    dll.DllGetClassObject.argtypes = [POINTER(GUID), POINTER(GUID), POINTER(c_void_p)]
    dll.DllGetClassObject.restype = c_long
    return dll


class TestNativeStaSentinelFinalizer(ut.TestCase):
    """Native in-process STA object: the harm side of the measurement.

    The sentinel (source/CppTestSrv/StaSentinel.cpp) is created on the
    main STA thread and owns a message-only window.  Its destructor
    calls DestroyWindow, which fails from any thread other than the
    window's owner, and records where it ran.  Activation is
    registration-free (DllGetClassObject directly): ThreadingModel is
    only registry metadata COM consults at activation, and the
    scenario under test is a direct pointer obtained in one apartment
    being released from another.
    """

    CLSID = GUID("{0B18BD05-CDEE-4F9C-9612-83866BCEF218}")

    def setUp(self):
        self.dll = _load_sta_sentinel()
        if self.dll is None:
            self.skipTest("depends on the StaSentinel test DLL being built")

    def _create_sentinel(self):
        from comtypes.server import IClassFactory

        factory_ptr = c_void_p()
        hr = self.dll.DllGetClassObject(
            byref(self.CLSID), byref(IClassFactory._iid_), byref(factory_ptr)
        )
        self.assertEqual(hr, 0)
        factory = cast(factory_ptr, POINTER(IClassFactory))
        self.dll.StaSentinelReset()
        return factory.CreateInstance(interface=IUnknown)

    def _record(self) -> _StaSentinelRecord:
        rec = _StaSentinelRecord()
        self.dll.StaSentinelGetLastRecord(byref(rec))
        return rec

    def _cleanup_window(self, rec: _StaSentinelRecord) -> None:
        # If the destructor ran on the wrong thread, its DestroyWindow
        # failed and the window leaked; destroy it here, on the owning
        # thread, before asserting, so a failure does not pollute the
        # rest of the suite.
        if not rec.destroy_window_ok and rec.hwnd:
            _user32.DestroyWindow(c_void_p(rec.hwnd))

    def test_drop_in_same_apartment_destroys_window(self):
        # The straight ball: dropping where it was created runs the
        # destructor on the owning thread and cleanup succeeds.
        sentinel = self._create_sentinel()
        del sentinel
        rec = self._record()
        self._cleanup_window(rec)
        self.assertEqual(rec.dtor_thread_id, rec.ctor_thread_id)
        self.assertTrue(rec.destroy_window_ok)
        self.assertEqual(rec.live_count, 0)

    def _check_cross_apartment(self, scenario: str) -> None:
        sentinel = self._create_sentinel()
        holder = [sentinel]
        del sentinel
        info: dict = {}
        _drop_in_thread(holder, scenario, info)
        rec = self._record()
        self._cleanup_window(rec)
        self.assertEqual(rec.live_count, 0)
        self.assertEqual(
            rec.dtor_thread_id,
            info["worker_tid"],
            msg=_characterization_msg(
                f"native STA sentinel dropped in {scenario} thread",
                "the destructor running on the dropping thread, not "
                "the STA thread that created the object",
                "the destructor running in the owning apartment "
                "regardless of which thread drops the last wrapper",
            ),
        )
        # The harm: STA-affine cleanup in the destructor silently
        # fails from the wrong thread.
        self.assertFalse(
            rec.destroy_window_ok,
            msg=_characterization_msg(
                f"native STA sentinel dropped in {scenario} thread",
                "DestroyWindow in the destructor failing (error "
                f"{rec.destroy_window_error}) because the window "
                "belongs to the creating thread",
                "the destructor's cleanup succeeding regardless of "
                "which thread drops the last wrapper",
            ),
        )
        if scenario in ("uninitialized", "after_couninitialize"):
            self.assertEqual(rec.dtor_apartment_hr, CO_E_NOTINITIALIZED)
        else:
            self.assertEqual(rec.dtor_apartment_hr, 0)

    def test_drop_in_mta_thread(self):
        self._check_cross_apartment("mta")

    def test_drop_in_other_sta_thread(self):
        self._check_cross_apartment("other_sta")

    def test_drop_in_uninitialized_thread(self):
        self._check_cross_apartment("uninitialized")

    def test_drop_after_couninitialize(self):
        self._check_cross_apartment("after_couninitialize")


class TestOutRecordFinalizerCrossApartment(ut.TestCase):
    """The [out] record finalizer, which depends on outrec_lifetime_impl.

    On main, a returned record has no finalizer at all, so dropping it
    anywhere leaks its sentinel.  On ``outrec_lifetime_impl`` a
    ``weakref.finalize`` RecordClear is attached, but it runs on the
    dropping thread, so dropping in an MTA thread makes RecordClear
    release the sentinel pointer from the wrong apartment.  Either way
    the pinned current behaviour is the same (sentinel stays alive), for
    different reasons; the assertion message says what to check when
    that changes.
    """

    def test_drop_out_record_in_mta_thread(self):
        from comtypes import CLSCTX_LOCAL_SERVER
        from comtypes.client import CreateObject, GetModule

        try:
            GetModule(("{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}", 1, 0, 0))
            import comtypes.gen.ComtypesCppTestSrvLib as srvlib
        except (ImportError, OSError):
            self.skipTest("depends on the out-of-process COM server")
        obj = CreateObject(
            "Comtypes.OutRecordTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=srvlib.IOutRecordTest,
        )
        rec = obj.GetRecord(4)
        self.assertEqual(obj.GetLiveSentinelCount(), 1)
        # Read the sentinel address as a raw pointer value, without
        # creating a wrapper for rec.unk: whether such a borrowed view's
        # __del__ releases differs between main and outrec_lifetime_impl
        # (the #1012 borrowed-view change), and this test must not
        # depend on that.  The address is only used for cleanup below,
        # and only if the sentinel is still alive then.
        unk_offset = srvlib.StructOutRecordTest.unk.offset
        unk_addr = c_void_p.from_address(addressof(rec) + unk_offset).value
        holder = [rec]
        del rec
        _drop_in_thread(holder, "mta")
        count = obj.GetLiveSentinelCount()
        if count:
            # Discharge the leaked obligation in the owning apartment so
            # the sentinel does not pollute later tests' counts.  The
            # record's BSTR field cannot be recovered this way (the
            # record memory is gone); that small leak is part of the
            # pinned behaviour.
            leaked = cast(unk_addr, POINTER(IUnknown))
            del leaked
        self.assertEqual(
            count,
            1,
            msg=_characterization_msg(
                "out record dropped in MTA thread",
                "the sentinel staying alive (count 1): on main because "
                "the record has no finalizer yet, on "
                "outrec_lifetime_impl because its RecordClear finalizer "
                "ran in the MTA thread and the recursive Release "
                "silently failed there",
                "the count dropping to 0, the record's contents "
                "released regardless of the dropping thread; note this "
                "requires both outrec_lifetime_impl's finalizer and a "
                "cross-apartment discharge mechanism",
            ),
        )


if __name__ == "__main__":
    ut.main()
