import ctypes
import gc
import unittest

from comtypes import COMObject, IUnknown
from comtypes.automation import VARIANT, _midlSAFEARRAY


class Owner(COMObject):
    _com_interfaces_ = [IUnknown]


class PointerField(ctypes.Structure):
    _fields_ = [("pointer", ctypes.POINTER(IUnknown))]


class BorrowedCOMPointerTest(unittest.TestCase):
    def test_destroying_contents_view_does_not_release(self):
        owner = Owner()
        pointer = owner.QueryInterface(IUnknown)
        # An extra reference keeps the object alive even if destroying
        # the view wrongly releases one, so cleanup stays safe.
        pointer.AddRef()
        holder = ctypes.pointer(pointer)
        view = holder.contents
        self.assertIs(view._b_base_, holder)
        self.assertEqual(owner._refcnt.value, 2)

        try:
            del view
            gc.collect()
            self.assertEqual(owner._refcnt.value, 2)
            # Release the extra reference. This is only reached when
            # the view did not release one of its own.
            pointer.Release()
        finally:
            # Unconditional cleanup: destroying `pointer` releases the
            # QueryInterface reference, bringing the count to zero on
            # both the passing and the failing path.
            del holder, pointer
            gc.collect()

        self.assertEqual(owner._refcnt.value, 0)

    def test_destroying_field_view_does_not_release(self):
        owner = Owner()
        pointer = owner.QueryInterface(IUnknown)
        # An extra reference keeps the object alive even if destroying
        # the view wrongly releases one, so cleanup stays safe.
        pointer.AddRef()
        holder = PointerField(pointer)
        view = holder.pointer
        self.assertIs(view._b_base_, holder)
        self.assertEqual(owner._refcnt.value, 2)

        try:
            del view
            gc.collect()
            self.assertEqual(owner._refcnt.value, 2)
            # Release the extra reference. This is only reached when
            # the view did not release one of its own.
            pointer.Release()
        finally:
            # Unconditional cleanup: destroying `pointer` releases the
            # QueryInterface reference, bringing the count to zero on
            # both the passing and the failing path.
            del holder, pointer
            gc.collect()

        self.assertEqual(owner._refcnt.value, 0)

    def test_variant_and_returned_pointer_own_separate_references(self):
        owner = Owner()
        pointer = owner.QueryInterface(IUnknown)
        variant = VARIANT(pointer)
        self.assertEqual(owner._refcnt.value, 2)
        returned = variant.value
        self.assertEqual(owner._refcnt.value, 3)
        del returned
        gc.collect()
        self.assertEqual(owner._refcnt.value, 2)
        variant.value = None
        self.assertEqual(owner._refcnt.value, 1)

    def test_safearray_and_unpacked_pointers_own_separate_references(self):
        owner = Owner()
        pointer = owner.QueryInterface(IUnknown)
        array = _midlSAFEARRAY(type(pointer)).from_param([pointer, pointer])
        gc.collect()
        self.assertEqual(owner._refcnt.value, 3)
        returned = array[0]
        gc.collect()
        self.assertEqual(owner._refcnt.value, 5)
        del returned
        gc.collect()
        self.assertEqual(owner._refcnt.value, 3)
        del array
        gc.collect()
        self.assertEqual(owner._refcnt.value, 1)
