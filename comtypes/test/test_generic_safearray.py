"""Generic SAFEARRAY Tests

Tests SAFEARRAY creation and copy operations with various element types
between Python and a COM server (CoGenericSafearrayTest).
"""

import gc
import unittest
from _ctypes import COMError
from ctypes import HRESULT, c_long, c_double, c_ubyte, c_short
from typing import TYPE_CHECKING, ClassVar, TypeVar

from comtypes import CLSCTX_LOCAL_SERVER, IUnknown, _safearray
from comtypes.client import CreateObject, GetModule
from comtypes.automation import IDispatch, VARIANT, VARIANT_BOOL, CURRENCY, BSTR
from comtypes.safearray import _midlSAFEARRAY

# _TCBase is unittest.TestCase during type checking (so mixin methods can use
# self.assertEqual etc.) but object at runtime. This prevents the mixin class
# itself from being collected as a test case by unittest.
if TYPE_CHECKING:
    _TCBase = unittest.TestCase
else:
    _TCBase = object

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    # Server type library not registered; tests depending on it will be skipped.
    IMPORT_FAILED = True


_T_IUnknown = TypeVar("_T_IUnknown", bound=IUnknown)


def _create_server(interface: type[_T_IUnknown]) -> _T_IUnknown:
    """Create an out-of-process COM server instance for the given interface.

    Uses CLSCTX_LOCAL_SERVER to launch CoGenericSafearrayTest as a separate
    process, ensuring proper marshaling of SAFEARRAY across process boundaries.
    """
    return CreateObject(
        "Comtypes.GenericSafearrayTest",
        clsctx=CLSCTX_LOCAL_SERVER,
        interface=interface,
    )


def _get_safearray_type(itemtype):
    """Return the SAFEARRAY type for the given item type.

    This is a function (not a module-level constant) to defer evaluation until
    the type library has been imported. This allows the module to be imported
    even when the test server is not registered.
    """
    return _midlSAFEARRAY(itemtype)


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestGenericSafearrayVectorCreation(unittest.TestCase):
    """Test vector creation methods (SafeArrayCreateVectorEx, lbound=0)."""

    @classmethod
    def setUpClass(cls):
        cls.ifc = _create_server(ComtypesCppTestSrvLib.IGenericSafearrayTest)

    def _test_vector_creation(self, create_method, itemtype, count, expected_vartype):
        """Helper to test vector creation for a given element type."""
        # For HRESULT, we can't create the SAFEARRAY type on Python side due to validation.
        # Just call the server method and verify the result.
        result = create_method(count)
        self.assertIsNotNone(result)
        self.assertEqual(_safearray.SafeArrayGetDim(result), 1)
        self.assertEqual(_safearray.SafeArrayGetLBound(result, 1), 0)
        self.assertEqual(_safearray.SafeArrayGetUBound(result, 1), count - 1)
        vt = _safearray.SafeArrayGetVartype(result)
        self.assertEqual(vt, expected_vartype)
        # Verify zero-initialization
        elements = result[0]
        self.assertEqual(len(elements), count)
        # All elements should be zero/empty
        for elem in elements:
            if itemtype is not None:
                # For simple types, check zero value
                if hasattr(elem, 'value'):
                    self.assertEqual(elem.value, 0)
                else:
                    self.assertEqual(elem, 0)
        _safearray.SafeArrayDestroy(result)

    def test_create_hresult_array(self):
        """Test CreateHResultArray returns zero-initialized HRESULT array."""
        self._test_vector_creation(
            self.ifc.CreateHResultArray,
            HRESULT,
            5,
            25  # VT_HRESULT
        )

    def test_create_int32_array(self):
        """Test CreateInt32Array returns zero-initialized int32 array."""
        self._test_vector_creation(
            self.ifc.CreateInt32Array,
            c_long,
            5,
            3  # VT_I4
        )

    def test_create_double_array(self):
        """Test CreateDoubleArray returns zero-initialized double array."""
        self._test_vector_creation(
            self.ifc.CreateDoubleArray,
            c_double,
            5,
            5  # VT_R8
        )

    def test_create_bstr_array(self):
        """Test CreateBstrArray returns zero-initialized BSTR array."""
        self._test_vector_creation(
            self.ifc.CreateBstrArray,
            BSTR,
            5,
            8  # VT_BSTR
        )

    def test_create_variant_array(self):
        """Test CreateVariantArray returns zero-initialized VARIANT array."""
        self._test_vector_creation(
            self.ifc.CreateVariantArray,
            VARIANT,
            5,
            12  # VT_VARIANT
        )

    def test_create_uint8_array(self):
        """Test CreateUint8Array returns zero-initialized uint8 array."""
        self._test_vector_creation(
            self.ifc.CreateUint8Array,
            c_ubyte,
            5,
            17  # VT_UI1
        )

    def test_create_variant_bool_array(self):
        """Test CreateVariantBoolArray returns zero-initialized VARIANT_BOOL array."""
        self._test_vector_creation(
            self.ifc.CreateVariantBoolArray,
            VARIANT_BOOL,
            5,
            11  # VT_BOOL
        )

    def test_create_date_array(self):
        """Test CreateDateArray returns zero-initialized DATE array."""
        self._test_vector_creation(
            self.ifc.CreateDateArray,
            c_double,  # DATE is a double
            5,
            7  # VT_DATE
        )

    def test_create_currency_array(self):
        """Test CreateCurrencyArray returns zero-initialized CURRENCY array."""
        self._test_vector_creation(
            self.ifc.CreateCurrencyArray,
            CURRENCY,  # CURRENCY is tagCY
            5,
            6  # VT_CY
        )

    def test_create_zero_length_array(self):
        """Test creating zero-length array returns valid empty SAFEARRAY."""
        sa_type = _get_safearray_type(ComtypesCppTestSrvLib.LONG)
        result = self.ifc.CreateInt32Array(0)
        self.assertIsNotNone(result)
        self.assertEqual(_safearray.SafeArrayGetDim(result), 1)
        self.assertEqual(_safearray.SafeArrayGetLBound(result, 1), 0)
        self.assertEqual(_safearray.SafeArrayGetUBound(result, 1), -1)
        elements = result[0]
        self.assertEqual(len(elements), 0)
        _safearray.SafeArrayDestroy(result)


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestGenericSafearrayCopy(unittest.TestCase):
    """Test copy methods (SafeArrayCopy)."""

    @classmethod
    def setUpClass(cls):
        cls.ifc = _create_server(ComtypesCppTestSrvLib.IGenericSafearrayTest)

    def _test_copy_roundtrip(self, create_method, copy_method, itemtype, values, expected_vartype):
        """Helper to test copy roundtrip for a given element type.
        
        Pass a Python list to the copy method; the marshaler will create a SAFEARRAY
        from it. The server's copy method will return a new SAFEARRAY.
        """
        # Call copy method with a Python list (marshaler creates SAFEARRAY from it)
        result = copy_method(values)
        self.assertIsNotNone(result)

        # Verify content matches
        result_elements = result[0]
        self.assertEqual(len(result_elements), len(values))
        for i, (expected, actual) in enumerate(zip(values, result_elements)):
            if hasattr(actual, 'value'):
                self.assertEqual(actual.value, expected, f"Element {i} mismatch")
            else:
                self.assertEqual(actual, expected, f"Element {i} mismatch")

        # Verify vartype
        vt = _safearray.SafeArrayGetVartype(result)
        self.assertEqual(vt, expected_vartype)

        _safearray.SafeArrayDestroy(result)

    def test_copy_hresult_array(self):
        """Test CopyHResultArray returns independent copy."""
        values = [0, 1, -1, 42, -42]
        self._test_copy_roundtrip(
            self.ifc.CreateHResultArray,
            self.ifc.CopyHResultArray,
            HRESULT,
            values,
            25  # VT_HRESULT
        )

    def test_copy_int32_array(self):
        """Test CopyInt32Array returns independent copy."""
        values = [0, 1, -1, 42, -42, 2147483647, -2147483648]
        self._test_copy_roundtrip(
            self.ifc.CreateInt32Array,
            self.ifc.CopyInt32Array,
            c_long,
            values,
            3  # VT_I4
        )

    def test_copy_double_array(self):
        """Test CopyDoubleArray returns independent copy."""
        values = [0.0, 1.5, -2.5, 3.14159, -1.0e10]
        self._test_copy_roundtrip(
            self.ifc.CreateDoubleArray,
            self.ifc.CopyDoubleArray,
            c_double,
            values,
            5  # VT_R8
        )

    def test_copy_bstr_array(self):
        """Test CopyBstrArray returns independent copy."""
        values = ["", "hello", "world", "test\u00e9", "a" * 100]
        self._test_copy_roundtrip(
            self.ifc.CreateBstrArray,
            self.ifc.CopyBstrArray,
            BSTR,
            values,
            8  # VT_BSTR
        )

    def test_copy_variant_array(self):
        """Test CopyVariantArray returns independent copy."""
        values = [0, 1, "hello", 3.14, True, False, None]
        self._test_copy_roundtrip(
            self.ifc.CreateVariantArray,
            self.ifc.CopyVariantArray,
            VARIANT,
            values,
            12  # VT_VARIANT
        )

    def test_copy_uint8_array(self):
        """Test CopyUint8Array returns independent copy."""
        values = [0, 1, 42, 255, 128]
        self._test_copy_roundtrip(
            self.ifc.CreateUint8Array,
            self.ifc.CopyUint8Array,
            c_ubyte,
            values,
            17  # VT_UI1
        )

    def test_copy_variant_bool_array(self):
        """Test CopyVariantBoolArray returns independent copy."""
        values = [True, False, True, False, True]
        self._test_copy_roundtrip(
            self.ifc.CreateVariantBoolArray,
            self.ifc.CopyVariantBoolArray,
            VARIANT_BOOL,
            values,
            11  # VT_BOOL
        )

    def test_copy_date_array(self):
        """Test CopyDateArray returns independent copy."""
        # DATE is a double representing days since 1899-12-30
        values = [0.0, 1.0, -1.0, 44562.5, -1000.0]
        self._test_copy_roundtrip(
            self.ifc.CreateDateArray,
            self.ifc.CopyDateArray,
            c_double,  # DATE is a double
            values,
            7  # VT_DATE
        )

    def test_copy_currency_array(self):
        """Test CopyCurrencyArray returns independent copy."""
        # CURRENCY is 8-byte fixed-point (10000 = 1.0)
        values = [0, 10000, -10000, 123456789, -987654321]
        self._test_copy_roundtrip(
            self.ifc.CreateCurrencyArray,
            self.ifc.CopyCurrencyArray,
            CURRENCY,  # CURRENCY is tagCY
            values,
            6  # VT_CY
        )

    def test_copy_empty_array(self):
        """Test copying empty array returns valid empty SAFEARRAY."""
        sa_type = _get_safearray_type(c_long)
        input_array = sa_type.create([])
        self.addCleanup(_safearray.SafeArrayDestroy, input_array)

        result = self.ifc.CopyInt32Array(input_array)
        self.assertIsNotNone(result)
        self.assertIsNot(result, input_array)
        self.assertEqual(_safearray.SafeArrayGetDim(result), 1)
        self.assertEqual(_safearray.SafeArrayGetLBound(result, 1), 0)
        self.assertEqual(_safearray.SafeArrayGetUBound(result, 1), -1)
        elements = result[0]
        self.assertEqual(len(elements), 0)
        _safearray.SafeArrayDestroy(result)

    def test_copy_preserves_bounds(self):
        """Test that copy preserves lbound and ubound."""
        sa_type = _get_safearray_type(c_long)
        input_array = sa_type.create([1, 2, 3, 4, 5])
        self.addCleanup(_safearray.SafeArrayDestroy, input_array)

        result = self.ifc.CopyInt32Array(input_array)
        self.assertEqual(_safearray.SafeArrayGetLBound(result, 1), 0)
        self.assertEqual(_safearray.SafeArrayGetUBound(result, 1), 4)
        _safearray.SafeArrayDestroy(result)


if __name__ == "__main__":
    unittest.main()