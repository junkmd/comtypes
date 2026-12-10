"""Tests for VT_HRESULT SAFEARRAY creation (normal code path).

These tests verify that creating SAFEARRAY of VT_HRESULT now works correctly
after the validation was removed (issue #668 resolved).

See: https://github.com/enthought/comtypes/issues/668
"""

import unittest
from ctypes import HRESULT

import comtypes.safearray
from comtypes.safearray import _midlSAFEARRAY
from comtypes import _safearray


class TestVT_HRESULT_Creation(unittest.TestCase):
    """Tests for VT_HRESULT SAFEARRAY creation.

    These tests verify that creating SAFEARRAY of VT_HRESULT works correctly
    now that the validation has been removed.
    """

    def test_create_works(self):
        """Test that _midlSAFEARRAY(HRESULT).create() works and returns valid array."""
        sa_type = _midlSAFEARRAY(HRESULT)
        result = sa_type.create([HRESULT(0), HRESULT(1), HRESULT(-1)])
        self.assertIsNotNone(result)
        self.assertEqual(_safearray.SafeArrayGetDim(result), 1)
        self.assertEqual(_safearray.SafeArrayGetLBound(result, 1), 0)
        self.assertEqual(_safearray.SafeArrayGetUBound(result, 1), 2)
        vt = _safearray.SafeArrayGetVartype(result)
        self.assertEqual(vt, 25)  # VT_HRESULT
        elements = result[0]
        self.assertEqual(len(elements), 3)
        self.assertEqual(elements[0].value, 0)
        self.assertEqual(elements[1].value, 1)
        self.assertEqual(elements[2].value, -1)
        _safearray.SafeArrayDestroy(result)

    def test_create_rectangular_works(self):
        """Test that _midlSAFEARRAY(HRESULT).create_rectangular() works."""
        sa_type = _midlSAFEARRAY(HRESULT)
        result = sa_type.create_rectangular([[HRESULT(0), HRESULT(1)], [HRESULT(2), HRESULT(3)]])
        self.assertIsNotNone(result)
        self.assertEqual(_safearray.SafeArrayGetDim(result), 2)
        self.assertEqual(_safearray.SafeArrayGetLBound(result, 1), 0)
        self.assertEqual(_safearray.SafeArrayGetUBound(result, 1), 1)
        self.assertEqual(_safearray.SafeArrayGetLBound(result, 2), 0)
        self.assertEqual(_safearray.SafeArrayGetUBound(result, 2), 1)
        vt = _safearray.SafeArrayGetVartype(result)
        self.assertEqual(vt, 25)  # VT_HRESULT
        elements = result[0]
        self.assertEqual(len(elements), 4)
        _safearray.SafeArrayDestroy(result)

    def test_create_from_ndarray_works(self):
        """Test that _midlSAFEARRAY(HRESULT).create_from_ndarray() works."""
        sa_type = _midlSAFEARRAY(HRESULT)
        try:
            import numpy as np
            arr = np.array([0, 1, 2], dtype=np.int32)
            result = sa_type.create_from_ndarray(arr)
            self.assertIsNotNone(result)
            self.assertEqual(_safearray.SafeArrayGetDim(result), 1)
            self.assertEqual(_safearray.SafeArrayGetLBound(result, 1), 0)
            self.assertEqual(_safearray.SafeArrayGetUBound(result, 1), 2)
            vt = _safearray.SafeArrayGetVartype(result)
            self.assertEqual(vt, 25)  # VT_HRESULT
            elements = result[0]
            self.assertEqual(len(elements), 3)
            _safearray.SafeArrayDestroy(result)
        except ImportError:
            self.skipTest("NumPy not available")

    def test_create_empty_works(self):
        """Test that creating empty HRESULT array works."""
        sa_type = _midlSAFEARRAY(HRESULT)
        result = sa_type.create([])
        self.assertIsNotNone(result)
        self.assertEqual(_safearray.SafeArrayGetDim(result), 1)
        self.assertEqual(_safearray.SafeArrayGetLBound(result, 1), 0)
        self.assertEqual(_safearray.SafeArrayGetUBound(result, 1), -1)
        elements = result[0]
        self.assertEqual(len(elements), 0)
        _safearray.SafeArrayDestroy(result)


if __name__ == "__main__":
    unittest.main()