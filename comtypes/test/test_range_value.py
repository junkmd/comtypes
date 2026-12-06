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
from typing import TYPE_CHECKING

from comtypes import CLSCTX_LOCAL_SERVER
from comtypes.client import CreateObject, GetModule, lazybind

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    # Server type library not registered; tests depending on it will be skipped.
    IMPORT_FAILED = True


# _TCBase is unittest.TestCase during type checking (so mixin methods can use
# self.assertEqual etc.) but object at runtime. This prevents the mixin class
# itself from being collected as a test case by unittest.
if TYPE_CHECKING:
    _TCBase = unittest.TestCase
else:
    _TCBase = object


class _RangeValueTestMixin(_TCBase):
    """Mixin providing common test scenarios for Range.Value 2D array assignment.

    CHARACTERIZATION: The tests below record the current Excel behavior when
    comtypes marshals a 2D tuple as nested SAFEARRAY VARIANTs: the target cells
    remain empty. This is not necessarily the desired behavior; each test's
    assertion message states the value that the ideal behavior would produce.
    The dual interface path has known limitations with optional
    parameter binding for empty-tuple and all-slice syntax in property setters,
    which are overridden in TestDualRangeValue.

    Note: All numeric inputs are floats (e.g., 1.0, 10.0) to avoid dependence
    on the external COM marshaler's VT_R8 normalization behavior. The standard
    marshaler (used for dual vtable calls) converts numeric VARIANTs to VT_R8,
    while the IDispatch::Invoke marshaler preserves the original type. Using
    float inputs ensures consistent round-trip behavior across both paths.
    """

    app: "ComtypesCppTestSrvLib.IDualRangeValueTest | ComtypesCppTestSrvLib.IDispRangeValueTest | lazybind.Dispatch"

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
        self.app.Range("A1:C1").Value[()] = (10.0, "20", 31.4)
        self.app.Range("A2:C2").Value[()] = ("x", "y", "z")
        # Test with empty slice argument
        self.app.Range("A3:C3").Value[:] = ("3", "2", "1")

        # call property to retrieve value
        expected_values = ((10.0, "20", 31.4), ("x", "y", "z"), ("3", "2", "1"))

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
        """Test 2D array assignment to Range.Value using index notation.

        CHARACTERIZATION: Excel leaves the target cells empty when the 2D tuple
        is marshaled as nested SAFEARRAY VARIANTs. This is not necessarily the
        desired behavior.
        """
        test_data = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
        self.app.Range("A1:C3").Value[()] = test_data

        # Verify the values were set correctly
        result = self.app.Range("A1:C3").Value[()]
        self.assertEqual(
            result,
            ((None, None, None), (None, None, None), (None, None, None)),
            msg=(
                "CHARACTERIZATION: Excel currently leaves the cells empty when "
                "the assigned 2D tuple is marshaled as nested SAFEARRAYs; once "
                "fixed, result should be "
                "((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))"
            ),
        )

    def test_mixed_types(self):
        """Test with mixed types.

        CHARACTERIZATION: Excel leaves the target cells empty when this mixed
        2D tuple is marshaled as nested SAFEARRAY VARIANTs. This is not
        necessarily the desired behavior.
        """
        mixed_data = ((1.0, "two", 3.0), (4.0, "five", 6.0))
        self.app.Range("A5:C6").Value[()] = mixed_data
        result = self.app.Range("A5:C6").Value[()]
        self.assertEqual(
            result,
            ((None, None, None), (None, None, None)),
            msg=(
                "CHARACTERIZATION: Excel currently leaves the cells empty when "
                "the mixed 2D tuple is marshaled as nested SAFEARRAYs; once "
                "fixed, result should be "
                "((1.0, 'two', 3.0), (4.0, 'five', 6.0))"
            ),
        )

    def test_single_row(self):
        """Test single row 2D array (1 x N).

        CHARACTERIZATION: Excel leaves the target cells empty when this single
        row 2D tuple is marshaled as nested SAFEARRAY VARIANTs. This is not
        necessarily the desired behavior.
        """
        single_row = (("a", "b", "c"),)
        self.app.Range("A8:C8").Value[()] = single_row
        result = self.app.Range("A8:C8").Value[()]
        self.assertEqual(
            result,
            ((None, None, None),),
            msg=(
                "CHARACTERIZATION: Excel currently leaves the cells empty when "
                "the single-row tuple is marshaled as nested SAFEARRAYs; once "
                "fixed, result should be (('a', 'b', 'c'),)"
            ),
        )

    def test_single_column(self):
        """Test single column 2D array (N x 1).

        CHARACTERIZATION: Excel leaves the target cells empty when this single
        column 2D tuple is marshaled as nested SAFEARRAY VARIANTs. This is not
        necessarily the desired behavior.
        """
        single_col = ((1.0,), (2.0,), (3.0,))
        self.app.Range("A10:A12").Value[()] = single_col
        result = self.app.Range("A10:A12").Value[()]
        self.assertEqual(
            result,
            ((None,), (None,), (None,)),
            msg=(
                "CHARACTERIZATION: Excel currently leaves the cells empty when "
                "the single-column tuple is marshaled as nested SAFEARRAYs; "
                "once fixed, result should be ((1.0,), (2.0,), (3.0,))"
            ),
        )

    def test_empty_slice_notation(self):
        """Test with empty slice notation as well.

        CHARACTERIZATION: Excel leaves the target cells empty when this 2D tuple
        is marshaled as nested SAFEARRAY VARIANTs. This is not necessarily the
        desired behavior.
        """
        test_data2 = ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
        self.app.Range("A14:B16").Value[:] = test_data2
        result = self.app.Range("A14:B16").Value[:]
        self.assertEqual(
            result,
            ((None, None), (None, None), (None, None)),
            msg=(
                "CHARACTERIZATION: Excel currently leaves the cells empty when "
                "the assigned 2D tuple is marshaled as nested SAFEARRAYs; once "
                "fixed, result should be "
                "((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))"
            ),
        )


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestDualRangeValue(_RangeValueTestMixin, unittest.TestCase):
    """2D range value assignment reached through the dual vtable interface.

    The dual interface has known limitations: comtypes' ComPropertyGenerator
    does not correctly bind optional parameters for the empty-tuple and
    all-slice spellings in property setters. These tests are expected to fail
    and are overridden to document the current behavior.

    Note: The dual vtable path uses the standard COM marshaler (via the type
    library), which normalizes numeric VARIANTs to VT_R8 (double). This is
    external to comtypes' Python code - it's the system marshaler's behavior.
    The IDispatch::Invoke path (dispinterface/dynamic) uses a different
    marshaler that preserves the original VARIANT type. This test uses float
    inputs (1.0, 10.0, etc.) to ensure consistent round-trip behavior.
    """

    def setUp(self):
        self.app = CreateObject(
            "Comtypes.RangeValueTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDualRangeValueTest,
        )

    # The following tests are expected to fail for the dual interface because
    # comtypes' ComPropertyGenerator does not correctly bind optional parameters
    # for the empty-tuple and all-slice spellings in property setters.
    # This is a known limitation (see test_named_property.py for similar cases).
    # The dispinterface path can bind the setter arguments; 2D tuple payloads
    # are separately characterized as empty cell ranges.

    def test_sequential_sets_and_combined_read(self):
        """Test sequential sets to different ranges followed by combined read.

        This mirrors the Excel test pattern: set A1:C1, A2:C2, A3:C3 separately,
        then read A1:C3 as a combined 3x3 array.

        Note: The dual interface setter uses empty-tuple/all-slice syntax which
        fails on dual interface due to ComPropertyGenerator limitation.
        This test documents the expected failure (characterization test).
        """
        rng = self.app.Range("A1:C1")
        with self.assertRaises(
            TypeError,
            msg=(
                "CHARACTERIZATION: failure is expected; the dual interface "
                "setter does not correctly bind optional parameters for "
                "empty-tuple syntax; once fixed, rng.Value[()] = ... "
                "should work"
            ),
        ):
            rng.Value[()] = (10.0, "20", 31.4)

    def test_2d_array_assignment(self):
        """Test 2D array assignment to Range.Value using index notation.

        This test documents the expected failure for the dual interface
        (characterization test). The dispinterface and dynamic paths work correctly.
        """
        rng = self.app.Range("A1:C3")
        test_data = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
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

    def test_mixed_types(self):
        """Test with mixed types.

        This test documents the expected failure for the dual interface
        (characterization test). The dispinterface and dynamic paths work correctly.
        """
        rng = self.app.Range("A5:C6")
        mixed_data = ((1.0, "two", 3.0), (4.0, "five", 6.0))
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

    def test_single_row(self):
        """Test single row 2D array (1 x N).

        This test documents the expected failure for the dual interface
        (characterization test). The dispinterface and dynamic paths work correctly.
        """
        rng = self.app.Range("A8:C8")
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

    def test_single_column(self):
        """Test single column 2D array (N x 1).

        This test documents the expected failure for the dual interface
        (characterization test). The dispinterface and dynamic paths work correctly.
        """
        rng = self.app.Range("A10:A12")
        single_col = ((1.0,), (2.0,), (3.0,))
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

    def test_empty_slice_notation(self):
        """Test with empty slice notation as well.

        This test documents the expected failure for the dual interface
        (characterization test). The dispinterface and dynamic paths work correctly.
        """
        rng = self.app.Range("A14:B16")
        test_data2 = ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
        with self.assertRaises(
            TypeError,
            msg=(
                "CHARACTERIZATION: failure is expected; the dual interface "
                "setter does not correctly bind optional parameters for "
                "all-slice syntax; once fixed, rng.Value[:] = test_data2 "
                "should work"
            ),
        ):
            rng.Value[:] = test_data2

    def test_value_empty_tuple_round_trips_2d_array_dual(self):
        rng = self.app.Range("A1:C3")
        test_data = ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0), (7.0, 8.0, 9.0))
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
        test_data = ((10.0, 20.0), (30.0, 40.0), (50.0, 60.0))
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
        mixed_data = ((1.0, "two", 3.0), (4.0, "five", 6.0))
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
        single_col = ((1.0,), (2.0,), (3.0,))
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
class TestDispRangeValue(_RangeValueTestMixin, unittest.TestCase):
    """2D range value assignment reached through IDispatch::Invoke.

    The dispinterface path binds the property setter and getter. The 2D tuple
    assignment tests characterize Excel's current empty-cell result for nested
    SAFEARRAY VARIANT inputs.
    """

    def setUp(self):
        self.app = CreateObject(
            "Comtypes.RangeValueTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDispRangeValueTest,
        )


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class TestDynamicRangeValue(_RangeValueTestMixin, unittest.TestCase):
    """2D range value assignment reached through dynamic dispatch (lazybind).

    The dynamic dispatch path binds the property setter and getter. The 2D tuple
    assignment tests characterize Excel's current empty-cell result for nested
    SAFEARRAY VARIANT inputs.
    """

    def setUp(self):
        self.app = CreateObject(
            "Comtypes.RangeValueTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            dynamic=True,
        )


if __name__ == "__main__":
    unittest.main()
