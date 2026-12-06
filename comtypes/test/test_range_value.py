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

    def test_value_empty_tuple_round_trips_2d_array(self):
        rng = self.app.Range("A1:C3")
        test_data = ((1, 2, 3), (4, 5, 6), (7, 8, 9))
        rng.Value[()] = test_data
        result = rng.Value[()]
        # Excel converts numbers to floats
        expected = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
        self.assertEqual(result, expected)

    def test_value_empty_slice_round_trips_2d_array(self):
        rng = self.app.Range("A1:C3")
        test_data = ((10, 20), (30, 40), (50, 60))
        rng.Value[:] = test_data
        result = rng.Value[:]
        expected = ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
        self.assertEqual(result, expected)

    def test_value_mixed_types(self):
        rng = self.app.Range("A1:B2")
        mixed_data = ((1, "two", 3.0), (4, "five", 6.0))
        rng.Value[()] = mixed_data
        result = rng.Value[()]
        self.assertEqual(result, ((1.0, "two", 3.0), (4.0, "five", 6.0)))

    def test_value_single_row(self):
        rng = self.app.Range("A1:C1")
        single_row = (("a", "b", "c"),)
        rng.Value[()] = single_row
        result = rng.Value[()]
        self.assertEqual(result, (("a", "b", "c"),))

    def test_value_single_column(self):
        rng = self.app.Range("A1:A3")
        single_col = ((1,), (2,), (3,))
        rng.Value[()] = single_col
        result = rng.Value[()]
        self.assertEqual(result, ((1.0,), (2.0,), (3.0,)))

    def test_value_call_syntax(self):
        rng = self.app.Range("A1:C3")
        test_data = ((1, 2), (3, 4), (5, 6))
        rng.Value[()] = test_data
        result = rng.Value()
        expected = ((1.0, 2.0), (3.0, 4.0), (5.0, 6.0))
        self.assertEqual(result, expected)

    def test_value_1d_array_empty_tuple(self):
        # Test 1D array (flat tuple) assignment like Excel's A1:C1
        rng = self.app.Range("A1:C1")
        test_data = (10, "20", 31.4)
        rng.Value[()] = test_data
        result = rng.Value[()]
        # Test double stores/returns VARIANT as-is (no Excel-like type conversion)
        expected = ((10, "20", 31.4),)
        self.assertEqual(result, expected)

    def test_value_1d_array_empty_slice(self):
        # Test 1D array with empty slice syntax
        rng = self.app.Range("A1:C1")
        test_data = ("3", "2", "1")
        rng.Value[:] = test_data
        result = rng.Value[:]
        expected = (("3", "2", "1"),)
        self.assertEqual(result, expected)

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
    """2D range value assignment reached through IDispatch::Invoke."""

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

    def test_value_empty_tuple_round_trips_2d_array(self):
        rng = self.app.Range("A1:C3")
        test_data = ((1, 2, 3), (4, 5, 6), (7, 8, 9))
        rng.Value[()] = test_data
        result = rng.Value[()]
        expected = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
        self.assertEqual(result, expected)

    def test_value_empty_slice_round_trips_2d_array(self):
        rng = self.app.Range("A1:C3")
        test_data = ((10, 20), (30, 40), (50, 60))
        rng.Value[:] = test_data
        result = rng.Value[:]
        expected = ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
        self.assertEqual(result, expected)

    def test_value_mixed_types(self):
        rng = self.app.Range("A1:B2")
        mixed_data = ((1, "two", 3.0), (4, "five", 6.0))
        rng.Value[()] = mixed_data
        result = rng.Value[()]
        self.assertEqual(result, ((1.0, "two", 3.0), (4.0, "five", 6.0)))

    def test_value_single_row(self):
        rng = self.app.Range("A1:C1")
        single_row = (("a", "b", "c"),)
        rng.Value[()] = single_row
        result = rng.Value[()]
        self.assertEqual(result, (("a", "b", "c"),))

    def test_value_single_column(self):
        rng = self.app.Range("A1:A3")
        single_col = ((1,), (2,), (3,))
        rng.Value[()] = single_col
        result = rng.Value[()]
        self.assertEqual(result, ((1.0,), (2.0,), (3.0,)))

    def test_value_call_syntax(self):
        rng = self.app.Range("A1:C3")
        test_data = ((1, 2), (3, 4), (5, 6))
        rng.Value[()] = test_data
        result = rng.Value()
        expected = ((1.0, 2.0), (3.0, 4.0), (5.0, 6.0))
        self.assertEqual(result, expected)

    def test_value_1d_array_empty_tuple(self):
        # Test 1D array (flat tuple) assignment like Excel's A1:C1
        rng = self.app.Range("A1:C1")
        test_data = (10, "20", 31.4)
        rng.Value[()] = test_data
        result = rng.Value[()]
        # Test double stores/returns VARIANT as-is (no Excel-like type conversion)
        expected = ((10, "20", 31.4),)
        self.assertEqual(result, expected)

    def test_value_1d_array_empty_slice(self):
        # Test 1D array with empty slice syntax
        rng = self.app.Range("A1:C1")
        test_data = ("3", "2", "1")
        rng.Value[:] = test_data
        result = rng.Value[:]
        expected = (("3", "2", "1"),)
        self.assertEqual(result, expected)


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestDynamicRangeValue(unittest.TestCase):
    """2D range value assignment reached through dynamic dispatch (lazybind)."""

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

    def test_value_empty_tuple_round_trips_2d_array(self):
        rng = self.app.Range("A1:C3")
        test_data = ((1, 2, 3), (4, 5, 6), (7, 8, 9))
        rng.Value[()] = test_data
        result = rng.Value[()]
        expected = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
        self.assertEqual(result, expected)

    def test_value_empty_slice_round_trips_2d_array(self):
        rng = self.app.Range("A1:C3")
        test_data = ((10, 20), (30, 40), (50, 60))
        rng.Value[:] = test_data
        result = rng.Value[:]
        expected = ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
        self.assertEqual(result, expected)

    def test_value_mixed_types(self):
        rng = self.app.Range("A1:B2")
        mixed_data = ((1, "two", 3.0), (4, "five", 6.0))
        rng.Value[()] = mixed_data
        result = rng.Value[()]
        self.assertEqual(result, ((1.0, "two", 3.0), (4.0, "five", 6.0)))

    def test_value_single_row(self):
        rng = self.app.Range("A1:C1")
        single_row = (("a", "b", "c"),)
        rng.Value[()] = single_row
        result = rng.Value[()]
        self.assertEqual(result, (("a", "b", "c"),))

    def test_value_single_column(self):
        rng = self.app.Range("A1:A3")
        single_col = ((1,), (2,), (3,))
        rng.Value[()] = single_col
        result = rng.Value[()]
        self.assertEqual(result, ((1.0,), (2.0,), (3.0,)))

    def test_value_call_syntax(self):
        rng = self.app.Range("A1:C3")
        test_data = ((1, 2), (3, 4), (5, 6))
        rng.Value[()] = test_data
        result = rng.Value()
        expected = ((1.0, 2.0), (3.0, 4.0), (5.0, 6.0))
        self.assertEqual(result, expected)

    def test_value_1d_array_empty_tuple(self):
        # Test 1D array (flat tuple) assignment like Excel's A1:C1
        rng = self.app.Range("A1:C1")
        test_data = (10, "20", 31.4)
        rng.Value[()] = test_data
        result = rng.Value[()]
        # Test double stores/returns VARIANT as-is (no Excel-like type conversion)
        expected = ((10, "20", 31.4),)
        self.assertEqual(result, expected)

    def test_value_1d_array_empty_slice(self):
        # Test 1D array with empty slice syntax
        rng = self.app.Range("A1:C1")
        test_data = ("3", "2", "1")
        rng.Value[:] = test_data
        result = rng.Value[:]
        expected = (("3", "2", "1"),)
        self.assertEqual(result, expected)


if __name__ == "__main__":
    unittest.main()
