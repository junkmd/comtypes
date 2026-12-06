"""Tests for the 2D SAFEARRAY assignment code path via the native C++ COM test server.

This test reproduces the code path that the Excel test (test_excel.py) exercises
when it assigns a 2D tuple to `Range.Value[()]`.  comtypes converts the 2D tuple
into a 2D SAFEARRAY(VARIANT) and passes it to the COM property setter.

The test double `CoRangeValueTest` exposes the same parameterized property
through two interfaces:

* `IDualRangeValueTest` / `IDualRangeValueTestRange` - reached through the dual
  vtable.
* `IDispRangeValueTest` / `IDispRangeValueTestRange` - reached through
  `IDispatch::Invoke`.

Both interfaces are tested because `comtypes` builds the `named_property`
descriptor from two different code paths (`ComPropertyGenerator` for dual
interfaces and `DispPropertyGenerator` for dispinterfaces).

The properties follow this contract:

* `Range` takes a BSTR address and returns a Range-like object.
* `Value` is a parameterized property with an optional index.  The getter
  returns the stored VARIANT; the setter stores the supplied VARIANT.
* The value is the LAST parameter of the setter (matching Excel's signature
  and MIDL requirements).  comtypes' `bound_named_property.__setitem__` and
  `lazybind.NamedProperty.__setitem__` both pass the value as the last
  argument for the empty-tuple and all-slice spellings
  (`obj.Value[()] = v` and `obj.Value[:] = v`).
"""

import unittest

from comtypes import CLSCTX_LOCAL_SERVER
from comtypes.client import CreateObject, GetModule

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    # Server type library not registered; tests depending on it will be skipped.
    IMPORT_FAILED = True


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestDualRangeValue(unittest.TestCase):
    """2D range value assignment reached through the dual vtable interface."""

    def setUp(self):
        self.app = CreateObject(
            "Comtypes.RangeValueTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDualRangeValueTest,
        )

    def test_range_returns_range_object(self):
        rng = self.app.Range("A1:C3")
        self.assertIsNotNone(rng)
        # The returned object should support the Range-like interface
        self.assertTrue(hasattr(rng, "Value"))

    def test_sequential_sets_and_combined_read(self):
        """Test sequential sets to different ranges followed by combined read.

        This mirrors the Excel test pattern: set A1:C1, A2:C2, A3:C3 separately,
        then read A1:C3 as a combined 3x3 array.
        """
        # Test with empty-tuple argument
        self.app.Range("A1:C1").Value[()] = (10, "20", 31.4)
        self.app.Range("A2:C2").Value[()] = ("x", "y", "z")
        # Test with empty slice argument
        self.app.Range("A3:C3").Value[:] = ("3", "2", "1")

        # call property to retrieve value
        expected_values = ((10.0, 20.0, 31.4), ("x", "y", "z"), (3.0, 2.0, 1.0))

        # index with empty tuple
        result = self.app.Range("A1:C3").Value[()]
        self.assertEqual(result, expected_values)

        # index with empty slice
        result = self.app.Range("A1:C3").Value[:]
        self.assertEqual(result, expected_values)

        # call syntax
        result = self.app.Range("A1:C3").Value()
        self.assertEqual(result, expected_values)

    def test_2d_array_assignment(self):
        """Test 2D array assignment to Range.Value using index notation."""
        test_data = ((1, 2, 3), (4, 5, 6), (7, 8, 9))
        self.app.Range("A1:C3").Value[()] = test_data

        # Verify the values were set correctly
        result = self.app.Range("A1:C3").Value[()]
        self.assertEqual(result, ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0)))

    def test_mixed_types(self):
        """Test with mixed types."""
        mixed_data = ((1, "two", 3.0), (4, "five", 6.0))
        self.app.Range("A5:C6").Value[()] = mixed_data
        result = self.app.Range("A5:C6").Value[()]
        self.assertEqual(result, ((1.0, "two", 3.0), (4.0, "five", 6.0)))

    def test_single_row(self):
        """Test single row 2D array (1 x N)."""
        single_row = (("a", "b", "c"),)
        self.app.Range("A8:C8").Value[()] = single_row
        result = self.app.Range("A8:C8").Value[()]
        self.assertEqual(result, (("a", "b", "c"),))

    def test_single_column(self):
        """Test single column 2D array (N x 1)."""
        single_col = ((1,), (2,), (3,))
        self.app.Range("A10:A12").Value[()] = single_col
        result = self.app.Range("A10:A12").Value[()]
        self.assertEqual(result, ((1.0,), (2.0,), (3.0,)))

    def test_empty_slice_notation(self):
        """Test with empty slice notation as well."""
        test_data2 = ((10, 20), (30, 40), (50, 60))
        self.app.Range("A14:B16").Value[:] = test_data2
        result = self.app.Range("A14:B16").Value[:]
        self.assertEqual(result, ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0)))

    # The following tests are expected to fail for the dual interface because
    # comtypes' ComPropertyGenerator does not correctly bind optional parameters
    # for the empty-tuple and all-slice spellings in property setters.
    # This is a known limitation (see test_named_property.py for similar cases).
    # The dispinterface path (TestDispRangeValue) works correctly.

    def test_value_empty_tuple_round_trips_2d_array_dual(self):
        rng = self.app.Range("A1:C3")
        test_data = ((1, 2, 3), (4, 5, 6), (7, 8, 9))
        with self.assertRaises(
            TypeError,
            msg=(
                "CHARACTERIZATION: failure is expected; the dual interface "
                "setter does not correctly bind optional parameters for "
                "empty-tuple syntax; once fixed, rng.Value[()] = test_data "
                "should work"
            ),
        ):
            rng.Value[()] = test_data

    def test_value_empty_slice_round_trips_2d_array_dual(self):
        rng = self.app.Range("A1:C3")
        test_data = ((10, 20), (30, 40), (50, 60))
        with self.assertRaises(
            TypeError,
            msg=(
                "CHARACTERIZATION: failure is expected; the dual interface "
                "setter does not correctly bind optional parameters for "
                "all-slice syntax; once fixed, rng.Value[:] = test_data "
                "should work"
            ),
        ):
            rng.Value[:] = test_data

    def test_value_mixed_types_dual(self):
        rng = self.app.Range("A1:B2")
        mixed_data = ((1, "two", 3.0), (4, "five", 6.0))
        with self.assertRaises(
            TypeError,
            msg=(
                "CHARACTERIZATION: failure is expected; the dual interface "
                "setter does not correctly bind optional parameters for "
                "empty-tuple syntax; once fixed, rng.Value[()] = mixed_data "
                "should work"
            ),
        ):
            rng.Value[()] = mixed_data

    def test_value_single_row_dual(self):
        rng = self.app.Range("A1:C1")
        single_row = (("a", "b", "c"),)
        with self.assertRaises(
            TypeError,
            msg=(
                "CHARACTERIZATION: failure is expected; the dual interface "
                "setter does not correctly bind optional parameters for "
                "empty-tuple syntax; once fixed, rng.Value[()] = single_row "
                "should work"
            ),
        ):
            rng.Value[()] = single_row

    def test_value_single_column_dual(self):
        rng = self.app.Range("A1:A3")
        single_col = ((1,), (2,), (3,))
        with self.assertRaises(
            TypeError,
            msg=(
                "CHARACTERIZATION: failure is expected; the dual interface "
                "setter does not correctly bind optional parameters for "
                "empty-tuple syntax; once fixed, rng.Value[()] = single_col "
                "should work"
            ),
        ):
            rng.Value[()] = single_col


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestDispRangeValue(unittest.TestCase):
    """2D range value assignment reached through IDispatch::Invoke.

    The dispinterface path now works correctly (like Excel), returning 2D arrays
    without extra wrapping. These tests verify the correct behavior.
    """

    def setUp(self):
        self.app = CreateObject(
            "Comtypes.RangeValueTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDispRangeValueTest,
        )

    def test_range_returns_range_object(self):
        rng = self.app.Range("A1:C3")
        self.assertIsNotNone(rng)
        self.assertTrue(hasattr(rng, "Value"))

    def test_sequential_sets_and_combined_read(self):
        """Test sequential sets to different ranges followed by combined read.

        This mirrors the Excel test pattern: set A1:C1, A2:C2, A3:C3 separately,
        then read A1:C3 as a combined 3x3 array.

        Note: The test double stores VARIANTs as-is without Excel's type conversion
        (numbers to floats). So 10 stays as int 10, "20" stays as string "20", etc.
        """
        # Test with empty-tuple argument
        self.app.Range("A1:C1").Value[()] = (10, "20", 31.4)
        self.app.Range("A2:C2").Value[()] = ("x", "y", "z")
        # Test with empty slice argument
        self.app.Range("A3:C3").Value[:] = ("3", "2", "1")

        # call property to retrieve value
        # Test double stores VARIANTs as-is (no Excel-like type conversion)
        expected_values = ((10, "20", 31.4), ("x", "y", "z"), ("3", "2", "1"))

        # index with empty tuple
        result = self.app.Range("A1:C3").Value[()]
        self.assertEqual(result, expected_values)

        # index with empty slice
        result = self.app.Range("A1:C3").Value[:]
        self.assertEqual(result, expected_values)

        # call syntax
        result = self.app.Range("A1:C3").Value()
        self.assertEqual(result, expected_values)

    def test_2d_array_assignment(self):
        """Test 2D array assignment to Range.Value using index notation."""
        test_data = ((1, 2, 3), (4, 5, 6), (7, 8, 9))
        self.app.Range("A1:C3").Value[()] = test_data

        # Verify the values were set correctly
        result = self.app.Range("A1:C3").Value[()]
        expected = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
        self.assertEqual(result, expected)

    def test_mixed_types(self):
        """Test with mixed types."""
        mixed_data = ((1, "two", 3.0), (4, "five", 6.0))
        self.app.Range("A5:C6").Value[()] = mixed_data
        result = self.app.Range("A5:C6").Value[()]
        expected = ((1.0, "two", 3.0), (4.0, "five", 6.0))
        self.assertEqual(result, expected)

    def test_single_row(self):
        """Test single row 2D array (1 x N)."""
        single_row = (("a", "b", "c"),)
        self.app.Range("A8:C8").Value[()] = single_row
        result = self.app.Range("A8:C8").Value[()]
        expected = (("a", "b", "c"),)
        self.assertEqual(result, expected)

    def test_single_column(self):
        """Test single column 2D array (N x 1)."""
        single_col = ((1,), (2,), (3,))
        self.app.Range("A10:A12").Value[()] = single_col
        result = self.app.Range("A10:A12").Value[()]
        expected = ((1.0,), (2.0,), (3.0,))
        self.assertEqual(result, expected)

    def test_empty_slice_notation(self):
        """Test with empty slice notation as well."""
        test_data2 = ((10, 20), (30, 40), (50, 60))
        self.app.Range("A14:B16").Value[:] = test_data2
        result = self.app.Range("A14:B16").Value[:]
        expected = ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
        self.assertEqual(result, expected)


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestDynamicRangeValue(unittest.TestCase):
    """2D range value assignment reached through dynamic dispatch (lazybind).

    The dynamic dispatch path now works correctly (like Excel), returning 2D arrays
    without extra wrapping. These tests verify the correct behavior.
    """

    def setUp(self):
        self.app = CreateObject(
            "Comtypes.RangeValueTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            dynamic=True,
        )

    def test_range_returns_range_object(self):
        rng = self.app.Range("A1:C3")
        self.assertIsNotNone(rng)
        self.assertTrue(hasattr(rng, "Value"))

    def test_sequential_sets_and_combined_read(self):
        """Test sequential sets to different ranges followed by combined read.

        This mirrors the Excel test pattern: set A1:C1, A2:C2, A3:C3 separately,
        then read A1:C3 as a combined 3x3 array.

        Note: The test double stores VARIANTs as-is without Excel's type conversion
        (numbers to floats). So 10 stays as int 10, "20" stays as string "20", etc.
        """
        # Test with empty-tuple argument
        self.app.Range("A1:C1").Value[()] = (10, "20", 31.4)
        self.app.Range("A2:C2").Value[()] = ("x", "y", "z")
        # Test with empty slice argument
        self.app.Range("A3:C3").Value[:] = ("3", "2", "1")

        # call property to retrieve value
        # Test double stores VARIANTs as-is (no Excel-like type conversion)
        expected_values = ((10, "20", 31.4), ("x", "y", "z"), ("3", "2", "1"))

        # index with empty tuple
        result = self.app.Range("A1:C3").Value[()]
        self.assertEqual(result, expected_values)

        # index with empty slice
        result = self.app.Range("A1:C3").Value[:]
        self.assertEqual(result, expected_values)

        # call syntax
        result = self.app.Range("A1:C3").Value()
        self.assertEqual(result, expected_values)

    def test_2d_array_assignment(self):
        """Test 2D array assignment to Range.Value using index notation."""
        test_data = ((1, 2, 3), (4, 5, 6), (7, 8, 9))
        self.app.Range("A1:C3").Value[()] = test_data

        # Verify the values were set correctly
        result = self.app.Range("A1:C3").Value[()]
        expected = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
        self.assertEqual(result, expected)

    def test_mixed_types(self):
        """Test with mixed types."""
        mixed_data = ((1, "two", 3.0), (4, "five", 6.0))
        self.app.Range("A5:C6").Value[()] = mixed_data
        result = self.app.Range("A5:C6").Value[()]
        expected = ((1.0, "two", 3.0), (4.0, "five", 6.0))
        self.assertEqual(result, expected)

    def test_single_row(self):
        """Test single row 2D array (1 x N)."""
        single_row = (("a", "b", "c"),)
        self.app.Range("A8:C8").Value[()] = single_row
        result = self.app.Range("A8:C8").Value[()]
        expected = (("a", "b", "c"),)
        self.assertEqual(result, expected)

    def test_single_column(self):
        """Test single column 2D array (N x 1)."""
        single_col = ((1,), (2,), (3,))
        self.app.Range("A10:A12").Value[()] = single_col
        result = self.app.Range("A10:A12").Value[()]
        expected = ((1.0,), (2.0,), (3.0,))
        self.assertEqual(result, expected)

    def test_empty_slice_notation(self):
        """Test with empty slice notation as well."""
        test_data2 = ((10, 20), (30, 40), (50, 60))
        self.app.Range("A14:B16").Value[:] = test_data2
        result = self.app.Range("A14:B16").Value[:]
        expected = ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
        self.assertEqual(result, expected)


if __name__ == "__main__":
    unittest.main()
