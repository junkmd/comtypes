"""Draft characterization tests for comtypes ownership invariants.

Priority 1: borrowed views (array element / struct field / .contents)
must not Release; explicit Release must not be repeated by __del__.
Priority 2: SAFEARRAY create() must validate array.array typecode.

Status: draft.  Tests marked CHARACTERIZATION pin current (buggy)
behavior and are expected to be updated when the fix lands.  Tests
marked INVARIANT state the desired behavior and are expectedFailure
until then.  Dangerous cases are skipped because running them on
current code is undefined behavior.

Three angles measure the same client-side ownership obligation:
the fake-counting unit tests below, ComObjectIntegrationTestCase
through a real COMObject and QueryInterface (part A), and
SentinelE2ETestCase through the out-of-process C++ sentinel server
(part B).  Their failure modes differ, so which angle fails
discriminates the cause.

No gc.collect() anywhere: the wrappers under test form no reference
cycles, so CPython refcounting destroys them deterministically at
del / end of statement.  A full gc.collect() in this suite's process
costs ~0.1s, and three per test made this file ~5s per CI job,
multiplied by every unit-tests matrix variant.
"""

import array
import unittest
from ctypes import (
    POINTER,
    Structure,
    addressof,
    c_long,
    c_void_p,
    cast,
    memmove,
    sizeof,
)
from unittest import mock

import comtypes.safearray
from comtypes import GUID, COMObject, IUnknown
from comtypes._safearray import SafeArrayDestroy
from comtypes.automation import _midlSAFEARRAY


class _CountingUnknown(IUnknown):
    """Interface whose AddRef/Release only count calls.

    The pointer value is fake; no COM method other than the counting
    AddRef/Release overrides may be called on it.  This isolates the
    wrapper-side ownership logic from a real COM object, whose
    refcount would go negative under the current double-Release bug.
    """

    _iid_ = GUID.create_new()
    _methods_ = []

    addrefs = 0
    releases = 0

    # NOTE: type(self) is the POINTER(_CountingUnknown) type, not
    # _CountingUnknown itself, so the counters must be updated on
    # _CountingUnknown explicitly; type(self).addrefs += 1 would
    # shadow the counter on the pointer type and leave this class's
    # counter at 0 (observed in CI, 2026-12-11).
    def AddRef(self):  # noqa: N802 - COM naming
        _CountingUnknown.addrefs += 1
        return _CountingUnknown.addrefs

    def Release(self):  # noqa: N802 - COM naming
        _CountingUnknown.releases += 1
        return _CountingUnknown.releases


_FAKE_ADDR = 0x1000
_FAKE_ADDR2 = 0x2000


def _fill_slot(slot_address, value=_FAKE_ADDR):
    """Write a raw pointer value into a slot without creating a wrapper.

    Simulates a callee filling an [out] array element / struct field
    with a reference it AddRef'd: the slot owns one obligation.
    """
    memmove(slot_address, addressof(c_void_p(value)), sizeof(c_void_p))


class _CountingTestCase(unittest.TestCase):
    def setUp(self):
        _CountingUnknown.addrefs = 0
        _CountingUnknown.releases = 0


class BorrowedViewTestCase(_CountingTestCase):
    """Inventory 1-3: views into existing storage are borrowed."""

    def test_array_element_view_characterization(self):
        # CHARACTERIZATION: each access creates a wrapper whose
        # __del__ Releases, although the slot owns only one reference.
        items = (POINTER(_CountingUnknown) * 1)()
        _fill_slot(addressof(items))
        items[0]
        items[0]
        self.assertEqual(_CountingUnknown.releases, 2)

    @unittest.expectedFailure
    def test_array_element_view_invariant(self):
        # INVARIANT: creating/destroying views changes nothing.
        items = (POINTER(_CountingUnknown) * 1)()
        _fill_slot(addressof(items))
        items[0]
        items[0]
        self.assertEqual(_CountingUnknown.releases, 0)

    def test_struct_field_view_characterization(self):
        # CHARACTERIZATION: same as array element, via struct field.
        class Holder(Structure):
            _fields_ = [("p", POINTER(_CountingUnknown))]

        holder = Holder()
        _fill_slot(addressof(holder))
        holder.p
        holder.p
        self.assertEqual(_CountingUnknown.releases, 2)

    @unittest.expectedFailure
    def test_struct_field_view_invariant(self):
        class Holder(Structure):
            _fields_ = [("p", POINTER(_CountingUnknown))]

        holder = Holder()
        _fill_slot(addressof(holder))
        holder.p
        holder.p
        self.assertEqual(_CountingUnknown.releases, 0)

    def test_contents_view_characterization(self):
        # CHARACTERIZATION: .contents view also Releases on __del__.
        slot = c_void_p(_FAKE_ADDR)
        pp = cast(addressof(slot), POINTER(POINTER(_CountingUnknown)))
        pp.contents
        pp.contents
        self.assertEqual(_CountingUnknown.releases, 2)

    @unittest.expectedFailure
    def test_contents_view_invariant(self):
        slot = c_void_p(_FAKE_ADDR)
        pp = cast(addressof(slot), POINTER(POINTER(_CountingUnknown)))
        pp.contents
        pp.contents
        self.assertEqual(_CountingUnknown.releases, 0)

    def test_slice_view_characterization(self):
        # CHARACTERIZATION: slice elements are views; destroying the
        # slice Releases once per element.  SAFEARRAY unpack of
        # interface elements currently balances its manual AddRef
        # against this Release, so both must change together.
        items = (POINTER(_CountingUnknown) * 2)()
        _fill_slot(addressof(items))
        _fill_slot(addressof(items) + sizeof(c_void_p))
        ptr = cast(addressof(items), POINTER(POINTER(_CountingUnknown)))
        elems = ptr[:2]
        del elems
        self.assertEqual(_CountingUnknown.releases, 2)

    def test_retained_view_aliases_slot(self):
        # CHARACTERIZATION (ctypes layer, by design): a retained view
        # follows the slot contents.  This is the documented ctypes
        # subobject behavior, not an invariant violation at this
        # layer; high-level APIs must not leak this aliasing.
        items = (POINTER(_CountingUnknown) * 1)()
        _fill_slot(addressof(items), _FAKE_ADDR)
        view = items[0]
        self.assertEqual(cast(view, c_void_p).value, _FAKE_ADDR)
        _fill_slot(addressof(items), _FAKE_ADDR2)
        self.assertEqual(cast(view, c_void_p).value, _FAKE_ADDR2)
        del view

    def test_null_view_no_release(self):
        # Regression: NULL views never Release, before or after fix.
        items = (POINTER(_CountingUnknown) * 1)()
        items[0]
        self.assertEqual(_CountingUnknown.releases, 0)

    @unittest.skip("design decision pending: container cleanup ownership")
    def test_container_discard_releases_slot(self):
        # INVARIANT (pending design): discarding a container that owns
        # slot references releases them exactly once.  Currently the
        # raw ctypes array has no cleanup, so this leaks; whether the
        # fix is an owning container type or high-level return paths
        # is undecided.
        items = (POINTER(_CountingUnknown) * 1)()
        _fill_slot(addressof(items))
        del items
        self.assertEqual(_CountingUnknown.releases, 1)


class ExplicitReleaseTestCase(_CountingTestCase):
    """Inventory 1-4: explicit Release vs __del__."""

    def _owning_wrapper(self):
        # Standalone wrapper (cast result), as returned by [out]
        # parameters and QueryInterface: owns one reference.
        return cast(c_void_p(_FAKE_ADDR), POINTER(_CountingUnknown))

    def test_owning_wrapper_del_releases_once(self):
        # The simplest normal case: an owning wrapper that is simply
        # dropped Releases exactly once.  Edge cases alone would not
        # catch a fix that breaks this straight path (e.g. never
        # Releasing, or Releasing on creation as well).
        p = self._owning_wrapper()
        del p
        self.assertEqual(_CountingUnknown.addrefs, 0)
        self.assertEqual(_CountingUnknown.releases, 1)

    def test_explicit_release_then_del_characterization(self):
        # CHARACTERIZATION: explicit Release is repeated by __del__.
        p = self._owning_wrapper()
        p.Release()
        del p
        self.assertEqual(_CountingUnknown.releases, 2)

    @unittest.expectedFailure
    def test_explicit_release_then_del_invariant(self):
        # INVARIANT: the explicit Release discharges the owned
        # reference; __del__ must not Release again.
        p = self._owning_wrapper()
        p.Release()
        del p
        self.assertEqual(_CountingUnknown.releases, 1)

    def test_addref_release_pair_then_del(self):
        # Regression guard for both current and fixed behavior: an
        # explicit AddRef/Release pair is balanced by itself, and
        # __del__ still discharges the owned reference.  A fix that
        # simply NULLs the pointer on any Release breaks this.
        p = self._owning_wrapper()
        p.AddRef()
        p.Release()
        del p
        self.assertEqual(_CountingUnknown.addrefs, 1)
        self.assertEqual(_CountingUnknown.releases, 2)


class _FinalReleaseCounter(COMObject):
    """COMObject that only records how often it reaches final release."""

    _com_interfaces_ = [IUnknown]

    def __init__(self):
        self.final_releases = 0

    def _final_release_(self):
        self.final_releases += 1


class ComObjectIntegrationTestCase(unittest.TestCase):
    """Part A: the same obligation, through COMObject + QueryInterface.

    Observable state is _final_release_ (refcount reaching zero) and,
    where a double Release must not cross zero, the refcount probed
    through a balanced AddRef/Release pair on a held reference (the
    server is ours, so the returned count is exact).  Crossing zero
    early is not an option: final release clears _com_pointers_, so
    any wrapper still held afterwards points at a freed vtable and
    its Release is an access violation (observed in CI, 2026-12-11).
    The held wrapper therefore carries two references, so the double
    Release under test lands at one instead of zero.
    """

    def _make_held(self, extra_refs=0):
        obj = _FinalReleaseCounter()
        hold = obj.QueryInterface(IUnknown)
        for _ in range(extra_refs):
            hold.AddRef()
        return obj, hold

    def _probe_refcount(self, hold):
        count = hold.AddRef() - 1
        hold.Release()
        return count

    def _drain(self, hold):
        # Discharge every reference `hold` carries, exactly reaching
        # zero on its destruction and never calling through the
        # freed vtable afterwards.
        for _ in range(self._probe_refcount(hold) - 1):
            hold.Release()

    def test_qi_wrapper_del_releases_once(self):
        # Normal case, integration angle: dropping the only owning
        # wrapper final-releases the object exactly once.
        obj = _FinalReleaseCounter()
        p = obj.QueryInterface(IUnknown)
        del p
        self.assertEqual(obj.final_releases, 1)

    def test_explicit_release_then_del_characterization(self):
        # CHARACTERIZATION: explicit Release is repeated by __del__.
        # Starting from hold(2) + p(1), two Releases land at one:
        # one of the held references was consumed by the repeat.
        obj, hold = self._make_held(extra_refs=1)
        p = obj.QueryInterface(IUnknown)
        p.Release()
        del p
        self.assertEqual(obj.final_releases, 0)
        self.assertEqual(self._probe_refcount(hold), 1)
        del hold
        self.assertEqual(obj.final_releases, 1)

    @unittest.expectedFailure
    def test_explicit_release_then_del_invariant(self):
        # INVARIANT: only p's own reference is discharged, leaving
        # both held references intact.
        obj, hold = self._make_held(extra_refs=1)
        p = obj.QueryInterface(IUnknown)
        p.Release()
        del p
        try:
            self.assertEqual(obj.final_releases, 0)
            self.assertEqual(self._probe_refcount(hold), 2)
        finally:
            self._drain(hold)
            del hold

    def test_addref_release_pair_then_del(self):
        # Regression guard: a balanced AddRef/Release pair plus
        # wrapper destruction discharges exactly the owned reference;
        # final release happens only when `hold` is dropped.
        obj, hold = self._make_held()
        p = obj.QueryInterface(IUnknown)
        p.AddRef()
        p.Release()
        del p
        self.assertEqual(obj.final_releases, 0)
        del hold
        self.assertEqual(obj.final_releases, 1)

    def _array_with_slot_reference(self):
        # Slot owns one reference.  Array assignment does not AddRef
        # (observed in CI: without the explicit AddRef, the views'
        # Releases cross zero), so the slot's obligation is created
        # explicitly and the source wrapper's own is discharged.
        obj, hold = self._make_held(extra_refs=1)
        items = (POINTER(IUnknown) * 1)()
        p = obj.QueryInterface(IUnknown)
        items[0] = p
        p.AddRef()
        del p
        self.assertEqual(obj.final_releases, 0)
        return obj, hold, items

    def test_array_element_view_characterization(self):
        # CHARACTERIZATION: two view accesses Release twice against
        # the slot's single obligation.  Starting from hold(2) +
        # slot(1), landing at one means a held reference was consumed.
        obj, hold, items = self._array_with_slot_reference()
        items[0]
        items[0]
        self.assertEqual(obj.final_releases, 0)
        self.assertEqual(self._probe_refcount(hold), 1)
        del hold, items
        self.assertEqual(obj.final_releases, 1)

    @unittest.expectedFailure
    def test_array_element_view_invariant(self):
        # INVARIANT: view creation/destruction changes nothing; all
        # three references (hold x2, slot) remain.
        obj, hold, items = self._array_with_slot_reference()
        items[0]
        items[0]
        try:
            self.assertEqual(obj.final_releases, 0)
            self.assertEqual(self._probe_refcount(hold), 3)
        finally:
            if self._probe_refcount(hold) > 1:
                # Discharge the slot obligation explicitly.
                items[0].Release()
            self._drain(hold)
            del hold, items


class SafeArrayArrayArrayTestCase(unittest.TestCase):
    """Inventory 4-6: create() must validate array.array typecode."""

    def test_matching_typecode(self):
        # Regression: matching typecode keeps working.
        sa = _midlSAFEARRAY(c_long).create(array.array("l", [11, 22, 33]))
        try:
            self.assertEqual(sa[0], (11, 22, 33))
        finally:
            SafeArrayDestroy(sa)

    @unittest.skip("dangerous on current code: over-read (GitHub #18)")
    def test_smaller_itemsize_rejected(self):
        # INVARIANT: 'b' elements are smaller than c_long; current
        # code memmoves past the end of the buffer.
        with self.assertRaises(TypeError):
            _midlSAFEARRAY(c_long).create(array.array("b", [1, 2, 3, 4]))

    def test_larger_itemsize_characterization(self):
        # CHARACTERIZATION: 'd' elements are truncated to c_long size.
        sa = _midlSAFEARRAY(c_long).create(array.array("d", [1.0]))
        try:
            self.assertEqual(sa[0], (0,))  # low 4 bytes of 1.0 on LE
        finally:
            SafeArrayDestroy(sa)

    @unittest.expectedFailure
    def test_larger_itemsize_invariant(self):
        sa = None
        try:
            with self.assertRaises(TypeError):
                sa = _midlSAFEARRAY(c_long).create(array.array("d", [1.0]))
        finally:
            if sa is not None:
                # Current code created it and create() leaves
                # _needsfree False; do not leak in the
                # expected-failure run.
                SafeArrayDestroy(sa)

    def test_same_size_different_typecode_characterization(self):
        # CHARACTERIZATION: float bits are reinterpreted as long.
        sa = _midlSAFEARRAY(c_long).create(array.array("f", [1.0]))
        try:
            self.assertEqual(sa[0], (1065353216,))
        finally:
            SafeArrayDestroy(sa)

    @unittest.expectedFailure
    def test_same_size_different_typecode_invariant(self):
        # INVARIANT: itemsize equality is not enough; typecode must
        # correspond to the element type.
        sa = None
        try:
            with self.assertRaises(TypeError):
                sa = _midlSAFEARRAY(c_long).create(array.array("f", [1.0]))
        finally:
            if sa is not None:
                SafeArrayDestroy(sa)

    @unittest.skip("dangerous on current code: integers become BSTR pointers")
    def test_owning_element_type_rejected(self):
        # INVARIANT: element types that own resources (BSTR, VARIANT,
        # interface pointers, records) reject array.array entirely.
        from comtypes import BSTR

        with self.assertRaises(TypeError):
            _midlSAFEARRAY(BSTR).create(array.array("Q", [0, 0]))

    @unittest.expectedFailure
    def test_rejection_allocates_nothing(self):
        # INVARIANT: validation happens before SAFEARRAY creation.
        original = comtypes.safearray.SafeArrayCreateVectorEx
        sa = None
        with mock.patch.object(
            comtypes.safearray, "SafeArrayCreateVectorEx", wraps=original
        ) as create_mock:
            try:
                with self.assertRaises(TypeError):
                    sa = _midlSAFEARRAY(c_long).create(array.array("f", [1.0]))
                create_mock.assert_not_called()
            finally:
                if sa is not None:
                    # Current code created it; do not leak in the
                    # expected-failure run.
                    SafeArrayDestroy(sa)


if __name__ == "__main__":
    unittest.main()


class SentinelE2ETestCase(unittest.TestCase):
    """Part B: the same obligation, through the C++ sentinel server.

    The server (CoOutRecordTest, out of process) is an independent
    implementation, so it is the oracle: GetLiveSentinelCount says
    whether the sentinel object still exists.  Exact AddRef/Release
    counts are not observable here, because the client-side proxy
    absorbs them; what is observable is premature death (a borrowed
    view destroying the proxy while its slot still owns the
    reference) and leaks (the sentinel outliving every wrapper).
    That is a different failure mode from parts A and the unit
    tests, which is the point of the second angle.  No server
    extension is needed for this: a server-held reference would
    only mask the premature death this part exists to observe.

    Server creation per test is a few milliseconds (the server
    process is already running); no gc.collect(), no find_memleak.
    """

    @classmethod
    def setUpClass(cls):
        from comtypes.client import GetModule

        try:
            GetModule(("{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}", 1, 0, 0))
            import comtypes.gen.ComtypesCppTestSrvLib as lib
        except (ImportError, OSError):
            raise unittest.SkipTest("This depends on the out of process COM-server.")
        cls.lib = lib

    def _server(self):
        from comtypes import CLSCTX_LOCAL_SERVER
        from comtypes.client import CreateObject

        return CreateObject(
            "Comtypes.OutRecordTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=self.lib.IOutRecordTest,
        )

    def _clear_record(self, obj, rec):
        # RecordClear releases the record's fields.  If the sentinel
        # is already dead, the unk slot dangles, so null it first and
        # let RecordClear free only the BSTR.
        from comtypes.recordinfo import GetRecordInfoFromGuids

        if obj.GetLiveSentinelCount() == 0:
            rec.unk = None
        ri = GetRecordInfoFromGuids(*self.lib.StructOutRecordTest._recordinfo_)
        ri.RecordClear(addressof(rec))

    def test_sentinel_wrapper_del_releases_once(self):
        # Normal case, E2E angle: dropping the owning wrapper
        # destroys the sentinel exactly once.
        obj = self._server()
        s = obj.GetSentinel()
        self.assertEqual(obj.GetLiveSentinelCount(), 1)
        del s
        self.assertEqual(obj.GetLiveSentinelCount(), 0)

    def test_explicit_release_then_del(self):
        # Explicit Release plus wrapper destruction: the proxy
        # absorbs the second Release, so the observable outcome is
        # the same as the correct one.  This guards against a leak
        # or crash on this route, not against the double Release
        # itself; parts A and the unit tests measure that.
        obj = self._server()
        s = obj.GetSentinel()
        s.Release()
        del s
        self.assertEqual(obj.GetLiveSentinelCount(), 0)

    def test_addref_release_pair_then_del(self):
        # Regression guard: a balanced pair plus destruction still
        # destroys the sentinel exactly once.
        obj = self._server()
        s = obj.GetSentinel()
        s.AddRef()
        s.Release()
        del s
        self.assertEqual(obj.GetLiveSentinelCount(), 0)

    def test_record_unk_view_characterization(self):
        # CHARACTERIZATION: two field accesses Release twice against
        # the record slot's single obligation, destroying the
        # sentinel while the record is still alive.
        obj = self._server()
        rec = obj.GetRecord(4)
        self.assertEqual(obj.GetLiveSentinelCount(), 1)
        rec.unk
        rec.unk
        self.assertEqual(obj.GetLiveSentinelCount(), 0)
        self._clear_record(obj, rec)

    @unittest.expectedFailure
    def test_record_unk_view_invariant(self):
        # INVARIANT: field access changes nothing; the sentinel
        # lives until the record's obligation is discharged.
        obj = self._server()
        rec = obj.GetRecord(4)
        rec.unk
        rec.unk
        try:
            self.assertEqual(obj.GetLiveSentinelCount(), 1)
        finally:
            self._clear_record(obj, rec)

    def test_variant_value_access_keeps_sentinel_alive(self):
        # The VARIANT value getter AddRefs, so each access returns
        # an owning wrapper; dropping them and then the VARIANT
        # destroys the sentinel exactly once.
        from comtypes.automation import VARIANT

        obj = self._server()
        s = obj.GetSentinel()
        v = VARIANT()
        v.value = s
        del s
        self.assertEqual(obj.GetLiveSentinelCount(), 1)
        v.value
        v.value
        self.assertEqual(obj.GetLiveSentinelCount(), 1)
        del v
        self.assertEqual(obj.GetLiveSentinelCount(), 0)

    def test_safearray_unpack_keeps_sentinel_alive(self):
        # SAFEARRAY unpack balances its manual AddRef against the
        # element wrappers' Release; this must change together with
        # the borrowed-view fix, or the sentinel leaks or dies early.
        obj = self._server()
        s = obj.GetSentinel()
        arr = _midlSAFEARRAY(POINTER(IUnknown)).from_param([s])
        del s
        self.assertEqual(obj.GetLiveSentinelCount(), 1)
        arr[0]
        self.assertEqual(obj.GetLiveSentinelCount(), 1)
        del arr
        self.assertEqual(obj.GetLiveSentinelCount(), 0)
