import array
import datetime
import unittest
from ctypes import POINTER, c_long, c_longlong, c_ulong, c_ulonglong, pointer
from decimal import Decimal

from comtypes import BSTR, IUnknown
from comtypes._safearray import (
    SAFEARRAY,
    SafeArrayCopy,
    SafeArrayDestroy,
    SafeArrayGetVartype,
)
from comtypes.automation import (
    VARIANT,
    VARIANT_BOOL,
    VT_ARRAY,
    VT_BSTR,
    VT_EMPTY,
    VT_I4,
    VT_R4,
    VT_R8,
    VT_RECORD,
    VT_VARIANT,
    _midlSAFEARRAY,
    tagCY,
)
from comtypes.safearray import (
    SafeArrayCreateEx,
    SafeArrayCreateVectorEx,
    create_rgsabound,
    safearray_as_ndarray,
)
from comtypes.test.find_memleak import find_memleak


def get_array(sa):
    """Get an array from a safe array type"""
    with safearray_as_ndarray:
        return sa[0]


def com_refcnt(o):
    """Return the COM refcount of an interface pointer"""
    import gc

    gc.collect()
    gc.collect()
    o.AddRef()
    return o.Release()


class VariantTestCase(unittest.TestCase):
    def test_VARIANT_array(self):
        v = VARIANT()
        v.value = ((1, 2, 3), ("foo", "bar", None))
        self.assertEqual(v.vt, VT_ARRAY | VT_VARIANT)
        self.assertEqual(v.value, ((1, 2, 3), ("foo", "bar", None)))

        def func():
            VARIANT((1, 2, 3), ("foo", "bar", None))

        # The VARIANT owns a SAFEARRAY of VARIANTs (with BSTR elements).
        # `mallocspy` counts these COM task allocations exactly, so a per-call
        # leak is detected deterministically. `working_set` was unreliable here
        # because it measures resident pages, and the first call in a process
        # faults in pages that look like a leak
        # (see https://github.com/enthought/comtypes/issues/971).
        bytes = find_memleak(func, target="mallocspy")
        self.assertFalse(bytes, "Leaks %d bytes" % bytes)

    def test_double_array(self):
        a = array.array("d", (3.14, 2.78))
        v = VARIANT(a)
        self.assertEqual(v.vt, VT_ARRAY | VT_R8)
        self.assertEqual(tuple(a.tolist()), v.value)

        def func():
            VARIANT(array.array("d", (3.14, 2.78)))

        # The VARIANT owns a SAFEARRAY of doubles. `mallocspy` counts this COM
        # task allocation exactly, unlike `working_set`, which measures
        # resident pages and reports first-call page faults as leaks
        # (see https://github.com/enthought/comtypes/issues/971).
        bytes = find_memleak(func, target="mallocspy")
        self.assertFalse(bytes, "Leaks %d bytes" % bytes)

    def test_float_array(self):
        a = array.array("f", (3.14, 2.78))
        v = VARIANT(a)
        self.assertEqual(v.vt, VT_ARRAY | VT_R4)
        self.assertEqual(tuple(a.tolist()), v.value)

    def test_2dim_array(self):
        data = ((1, 2, 3, 4), (5, 6, 7, 8), (9, 10, 11, 12))
        v = VARIANT(data)
        self.assertEqual(v.value, data)


class SafeArrayTestCase(unittest.TestCase):
    def test_equality(self):
        a = _midlSAFEARRAY(c_long)
        b = _midlSAFEARRAY(c_long)
        self.assertTrue(a is b)

        c = _midlSAFEARRAY(BSTR)
        d = _midlSAFEARRAY(BSTR)
        self.assertTrue(c is d)

        self.assertNotEqual(a, c)

        # XXX remove:
        self.assertEqual((a._itemtype_, a._vartype_), (c_long, VT_I4))
        self.assertEqual((c._itemtype_, c._vartype_), (BSTR, VT_BSTR))

    def test_VT_BSTR(self):
        t = _midlSAFEARRAY(BSTR)

        sa = t.from_param(["a", "b", "c"])
        self.assertEqual(sa[0], ("a", "b", "c"))
        self.assertEqual(SafeArrayGetVartype(sa), VT_BSTR)

    def test_VT_BSTR_leaks(self):
        sb = _midlSAFEARRAY(BSTR)

        def doit():
            sb.from_param(["foo", "bar"])

        # `from_param` creates a SAFEARRAY of BSTRs. `mallocspy` counts the
        # SAFEARRAY descriptor/data and the BSTR elements exactly, so a
        # per-call leak is detected deterministically. `working_set` was
        # unreliable here because it measures resident pages, and the first
        # call in a process faults in pages that look like a leak
        # (see https://github.com/enthought/comtypes/issues/971).
        bytes = find_memleak(doit, target="mallocspy")
        self.assertFalse(bytes, "Leaks %d bytes" % bytes)

    def test_VT_I4_leaks(self):
        sa = _midlSAFEARRAY(c_long)

        def doit():
            sa.from_param([1, 2, 3, 4, 5, 6])

        # `from_param` creates a SAFEARRAY of longs. `mallocspy` counts this
        # COM task allocation exactly, unlike `working_set`, which measures
        # resident pages and reports first-call page faults as leaks
        # (see https://github.com/enthought/comtypes/issues/971).
        bytes = find_memleak(doit, target="mallocspy")
        self.assertFalse(bytes, "Leaks %d bytes" % bytes)

    def test_VT_I4(self):
        t = _midlSAFEARRAY(c_long)

        sa = t.from_param([11, 22, 33])

        self.assertEqual(sa[0], (11, 22, 33))

        self.assertEqual(SafeArrayGetVartype(sa), VT_I4)

        # TypeError: len() of unsized object
        with self.assertRaises(TypeError):
            t.from_param(object())

    def test_VT_VARIANT(self):
        t = _midlSAFEARRAY(VARIANT)

        now = datetime.datetime.now()
        sa = t.from_param([11, "22", None, True, now, Decimal("3.14")])
        self.assertEqual(sa[0], (11, "22", None, True, now, Decimal("3.14")))

        self.assertEqual(SafeArrayGetVartype(sa), VT_VARIANT)

    def test_VT_BOOL(self):
        t = _midlSAFEARRAY(VARIANT_BOOL)

        sa = t.from_param([True, False, True, False])
        self.assertEqual(sa[0], (True, False, True, False))

    def test_VT_UNKNOWN_1(self):
        a = _midlSAFEARRAY(POINTER(IUnknown))
        t = _midlSAFEARRAY(POINTER(IUnknown))
        self.assertTrue(a is t)

        from comtypes.typeinfo import CreateTypeLib

        # will never be saved to disk
        punk = CreateTypeLib("spam").QueryInterface(IUnknown)

        # initial refcount
        initial = com_refcnt(punk)

        # This should increase the refcount by 1
        sa = t.from_param([punk])
        self.assertEqual(initial + 1, com_refcnt(punk))

        # Unpacking the array must not change the refcount, and must
        # return an equal object.
        self.assertEqual((punk,), sa[0])
        self.assertEqual(initial + 1, com_refcnt(punk))

        del sa
        self.assertEqual(initial, com_refcnt(punk))

        sa = t.from_param([None])
        self.assertEqual((POINTER(IUnknown)(),), sa[0])

    def test_VT_UNKNOWN_multi(self):
        a = _midlSAFEARRAY(POINTER(IUnknown))
        t = _midlSAFEARRAY(POINTER(IUnknown))
        self.assertTrue(a is t)

        from comtypes.typeinfo import CreateTypeLib

        # will never be saved to disk
        punk = CreateTypeLib("spam").QueryInterface(IUnknown)

        # initial refcount
        initial = com_refcnt(punk)

        # This should increase the refcount by 4
        sa = t.from_param((punk,) * 4)
        self.assertEqual(initial + 4, com_refcnt(punk))

        # Unpacking the array must not change the refcount, and must
        # return an equal object.
        self.assertEqual((punk,) * 4, sa[0])
        self.assertEqual(initial + 4, com_refcnt(punk))

        del sa
        self.assertEqual(initial, com_refcnt(punk))

        # This should increase the refcount by 2
        sa = t.from_param((punk, None, punk, None))
        self.assertEqual(initial + 2, com_refcnt(punk))

        null = POINTER(IUnknown)()
        self.assertEqual((punk, null, punk, null), sa[0])

        del sa
        self.assertEqual(initial, com_refcnt(punk))

        # repeat same test, with 2 different com pointers

        plib = CreateTypeLib("foo")
        a, b = com_refcnt(plib), com_refcnt(punk)
        sa = t.from_param([plib, punk, plib])

        ####        self.failUnlessEqual((plib, punk, plib), sa[0])
        self.assertEqual((a + 2, b + 1), (com_refcnt(plib), com_refcnt(punk)))

        del sa
        self.assertEqual((a, b), (com_refcnt(plib), com_refcnt(punk)))


class CreateRgsaboundTestCase(unittest.TestCase):
    def test_bounds(self):
        bounds = create_rgsabound((2, 0), (3, 0))
        self.assertEqual(
            [(bound.cElements, bound.lLbound) for bound in bounds],
            [(2, 0), (3, 0)],
        )

    def test_no_bounds(self):
        self.assertEqual(len(create_rgsabound()), 0)


class SafeArrayCreateExTestCase(unittest.TestCase):
    def test_success(self):
        bounds = create_rgsabound((1, 0))
        sa = SafeArrayCreateEx(VT_I4, 1, bounds, None)
        try:
            self.assertTrue(sa)
            self.assertEqual(SafeArrayGetVartype(sa), VT_I4)
        finally:
            SafeArrayDestroy(sa)

    def test_without_recordinfo(self):
        with self.assertRaises(TypeError):
            SafeArrayCreateEx(VT_RECORD, 1, create_rgsabound((1, 0)), None)

    def test_invalid_dimensions(self):
        with self.assertRaises(MemoryError):
            SafeArrayCreateEx(VT_I4, 0, create_rgsabound(), None)


class SafeArrayCreateVectorExTestCase(unittest.TestCase):
    def test_success(self):
        sa = SafeArrayCreateVectorEx(VT_I4, 0, 1, None)
        try:
            self.assertTrue(sa)
            self.assertEqual(SafeArrayGetVartype(sa), VT_I4)
        finally:
            SafeArrayDestroy(sa)

    def test_without_recordinfo(self):
        with self.assertRaises(TypeError):
            SafeArrayCreateVectorEx(VT_RECORD, 0, 1, None)

    def test_invalid_vartype(self):
        with self.assertRaises(MemoryError):
            SafeArrayCreateVectorEx(VT_EMPTY, 0, 1, None)


class SafeArrayCopyTestCase(unittest.TestCase):
    def test(self):
        sa_type = _midlSAFEARRAY(c_long)
        src = sa_type.from_param([10, 20, 30])
        copied = SafeArrayCopy(src)
        try:
            # `SafeArrayCopy` returns a plain `POINTER(SAFEARRAY)`, not the
            # type created by `_midlSAFEARRAY`.
            self.assertIsInstance(copied, POINTER(SAFEARRAY))
            self.assertNotIsInstance(copied, sa_type)
        finally:
            # The type from `_midlSAFEARRAY` has a `__del__` method that calls
            # `SafeArrayDestroy` automatically.
            # But the plain pointer does not have this, so we must call
            # `SafeArrayDestroy` ourselves to free the memory.
            SafeArrayDestroy(copied)


class SafeArrayCreateFromArrayArrayTestCase(unittest.TestCase):
    """`create()` treatment of `array.array` inputs (issue #18).

    The copy is a bitwise `memmove` sized by the element type, so a
    mismatched typecode must not over-read the input buffer, truncate
    elements, reinterpret bits, or duplicate the ownership obligation
    of resource-owning elements.
    """

    def assert_elements(self, sa, expected, msg=None):
        elements = sa[0]
        self.assertEqual(len(elements), len(expected), msg=msg)
        for index, (actual, element) in enumerate(zip(elements, expected)):
            with self.subTest(index=index):
                self.assertEqual(actual, element, msg=msg)

    def test_matching_typecodes(self):
        # The normal path, including the typecodes that reach the same
        # element type through VT_INT/VT_UINT (`i`/`I`) and the 64-bit
        # pair (`q`/`Q`).
        cases = [
            (c_long, "l", [11, 22, 33]),
            (c_long, "i", [11, 22, 33]),
            (c_ulong, "L", [11, 22, 33]),
            (c_ulong, "I", [11, 22, 33]),
            (c_longlong, "q", [11, -22, 33]),
            (c_ulonglong, "Q", [11, 22, 33]),
        ]
        for itemtype, typecode, values in cases:
            with self.subTest(itemtype=itemtype, typecode=typecode):
                sa = _midlSAFEARRAY(itemtype).create(array.array(typecode, values))
                try:
                    self.assert_elements(sa, tuple(values))
                finally:
                    # `create()` leaves `_needsfree` false; destroy explicitly.
                    SafeArrayDestroy(sa)

    def test_matching_empty_array(self):
        sa = _midlSAFEARRAY(c_long).create(array.array("l", []))
        try:
            self.assert_elements(sa, ())
        finally:
            SafeArrayDestroy(sa)

    def test_mismatched_typecodes_characterization(self):
        # CHARACTERIZATION: none of these is rejected; the bits are
        # truncated, reinterpreted, or sign-flipped instead.
        cases = [
            # Larger elements: only the low half of the double is copied.
            (array.array("d", [1.0]), (0,)),
            # Same size, different meaning: float bits read as a long.
            (array.array("f", [1.0]), (1065353216,)),
            # Same size, different sign: 2**31 read as a negative long.
            (array.array("L", [2**31]), (-(2**31),)),
            # Empty, but the typecode still does not match.
            (array.array("b", []), ()),
        ]
        for value, expected in cases:
            with self.subTest(typecode=value.typecode, values=list(value)):
                sa = _midlSAFEARRAY(c_long).create(value)
                try:
                    self.assert_elements(
                        sa,
                        expected,
                        msg=(
                            "CHARACTERIZATION: failure is expected; the "
                            f"typecode {value.typecode!r} does not match the "
                            "c_long element type, so once create() validates "
                            "typecodes this should raise TypeError instead "
                            f"of returning {expected!r}."
                        ),
                    )
                finally:
                    SafeArrayDestroy(sa)

    @unittest.skip("CHARACTERIZATION: smaller elements over-read the buffer")
    def test_smaller_typecode_characterization(self):
        # Smaller elements: four 1-byte elements are copied as four
        # 4-byte elements, so 12 bytes past the end of the input buffer
        # are read. Not run: the result is whatever heap data follows
        # the buffer, and the read itself can fault. Once create()
        # validates typecodes, this should raise TypeError.
        _midlSAFEARRAY(c_long).create(array.array("b", [1, 2, 3, 4]))

    def test_owning_element_type_characterization(self):
        # Integers must not become BSTR/VARIANT/interface pointers:
        # destroying the array would free addresses nobody allocated,
        # or free the same obligation twice.
        sa = _midlSAFEARRAY(BSTR).create(array.array("Q", [0, 0]))
        try:
            self.assert_elements(
                sa,
                (None, None),
                msg=(
                    "CHARACTERIZATION: failure is expected; integers must "
                    "not become BSTR pointers, so once create() validates "
                    "typecodes this should raise TypeError and BSTR "
                    "elements should be supplied as a list/tuple of strings."
                ),
            )
        finally:
            SafeArrayDestroy(sa)

    def test_structured_scalar_element_types_characterization(self):
        # VARIANT_BOOL and CY have list/tuple conversions; their raw
        # underlying representations are not accepted via array.array.
        sa = _midlSAFEARRAY(VARIANT_BOOL).create(array.array("h", [-1, 0]))
        try:
            self.assert_elements(
                sa,
                (True, False),
                msg=(
                    "CHARACTERIZATION: failure is expected; the raw "
                    "VARIANT_BOOL representation should not be accepted "
                    "via array.array, so once create() validates typecodes "
                    "this should raise TypeError and bool elements should "
                    "be supplied as a list/tuple."
                ),
            )
        finally:
            SafeArrayDestroy(sa)

        sa = _midlSAFEARRAY(tagCY).create(array.array("q", [1234500]))
        try:
            self.assert_elements(
                sa,
                (Decimal("123.45"),),
                msg=(
                    "CHARACTERIZATION: failure is expected; the raw CY "
                    "representation should not be accepted via array.array, "
                    "so once create() validates typecodes this should "
                    "raise TypeError and CY elements should be supplied "
                    "as a list/tuple of Decimal."
                ),
            )
        finally:
            SafeArrayDestroy(sa)

    def test_mismatch_through_other_entrances_characterization(self):
        # from_param and slot assignment funnel into create(), so the
        # same validation must apply there.
        sa_type = _midlSAFEARRAY(c_long)
        sa = sa_type.from_param(array.array("f", [1.0]))
        try:
            # `from_param` returns an owning wrapper; `del` destroys it.
            self.assert_elements(
                sa,
                (1065353216,),
                msg=(
                    "CHARACTERIZATION: failure is expected; from_param "
                    "funnels into create(), so once create() validates "
                    "typecodes this should raise TypeError instead of "
                    "reinterpreting float bits as a long."
                ),
            )
        finally:
            del sa

        # A pointer to an (initially NULL) SAFEARRAY slot, as a COM
        # server would receive for an [in, out] parameter.
        slot = pointer(sa_type())
        slot[0] = [11, 22]
        try:
            self.assert_elements(slot[0], (11, 22))
            slot[0] = array.array("f", [1.0])
            self.assert_elements(
                slot[0],
                (1065353216,),
                msg=(
                    "CHARACTERIZATION: failure is expected; slot "
                    "assignment funnels into create(), so once create() "
                    "validates typecodes this assignment should raise "
                    "TypeError and leave the slot holding (11, 22)."
                ),
            )
        finally:
            SafeArrayDestroy(slot[0])


if __name__ == "__main__":
    unittest.main()
