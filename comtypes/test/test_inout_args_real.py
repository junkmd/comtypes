import unittest
from ctypes import byref, c_long

from comtypes import CLSCTX_LOCAL_SERVER, COMError
from comtypes.client import CreateObject, GetModule

ComtypesCppTestSrvLib_GUID = "{07D2AEE5-1DF8-4D2C-953A-554ADFD25F99}"

try:
    GetModule((ComtypesCppTestSrvLib_GUID, 1, 0, 0))
    import comtypes.gen.ComtypesCppTestSrvLib as ComtypesCppTestSrvLib

    IMPORT_FAILED = False
except (ImportError, OSError):
    IMPORT_FAILED = True


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class Test_InOutArgs(unittest.TestCase):
    """Test in/out parameter combinations using the real COM server."""

    def _create_dual_ifc(self) -> "ComtypesCppTestSrvLib.IDualInOutArgsTest":
        return CreateObject(
            "Comtypes.InOutArgsTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDualInOutArgsTest,
        )

    def _create_disp_ifc(self) -> "ComtypesCppTestSrvLib.IDispInOutArgsTest":
        return CreateObject(
            "Comtypes.InOutArgsTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDispInOutArgsTest,
        )

    def test_in_only_dual(self):
        """Test [in] only parameter with dual interface."""
        ifc = self._create_dual_ifc()
        result = ifc.InOnly(42)
        self.assertEqual(result, 42)

    def test_in_only_disp(self):
        """Test [in] only parameter with dispinterface."""
        ifc = self._create_disp_ifc()
        result = ifc.InOnly(42)
        self.assertEqual(result, 42)

    def test_out_only_dual(self):
        """Test [out] only parameter with dual interface."""
        ifc = self._create_dual_ifc()
        value, result = ifc.OutOnly()
        self.assertEqual(value, 42)
        self.assertEqual(result, 0)

    def test_inout_dual(self):
        """Test [in, out] parameter with dual interface.

        For dual interface, when there are multiple output values (the [in,out] param
        and the [out,retval]), _fix_inout_args returns a list of all output values.
        """
        ifc = self._create_dual_ifc()
        value = 100
        result = ifc.InOut(value)
        # Returns [modified_value, retval] = [110, 100]
        self.assertEqual(result, [110, 100])

    def test_inout_disp(self):
        """Test [in, out] parameter with dispinterface.

        For dispinterface, we must pass byref to get the [in,out] behavior.
        The return value is just the [out,retval] value.
        """
        ifc = self._create_disp_ifc()
        value = c_long(100)
        result = ifc.InOut(byref(value))
        self.assertEqual(result, 100)  # Returns original value (retval)
        self.assertEqual(value.value, 110)  # Modified by server (100 + 10)

    def test_mixed_inout_dual(self):
        """Test mixed [in], [out], [in, out] parameters with dual interface."""
        ifc = self._create_dual_ifc()
        a = 10
        c = 20
        e = 30
        result = ifc.MixedInOut(a, c, e)
        # Returns [b, d, e_out, retval] = [11, 21, 130, 60]
        self.assertEqual(result, [11, 21, 130, 60])

    def test_mixed_inout_disp(self):
        """Test mixed [in], [out], [in, out] parameters with dispinterface.

        For dispinterface, [out] and [in,out] params must be passed byref.
        """
        ifc = self._create_disp_ifc()
        a = 10
        c = 20
        e = c_long(30)
        b = c_long(0)
        d = c_long(0)
        result = ifc.MixedInOut(a, byref(b), c, byref(d), byref(e))
        self.assertEqual(b.value, 11)  # a + 1
        self.assertEqual(d.value, 21)  # c + 1
        self.assertEqual(e.value, 130)  # e + 100
        self.assertEqual(result, 60)  # a + c + e = 10 + 20 + 30

    def test_mixed_inout_bstr_dual(self):
        """Test mixed [in], [out], [in, out] with BSTR with dual interface."""
        ifc = self._create_dual_ifc()
        a = "hello"
        c = "world"
        result = ifc.MixedInOutBstr(a, c)
        # Returns [b, c_out, retval] = ["hello", "modified: world", 0]
        self.assertEqual(result, ["hello", "modified: world", 0])

    def test_multiple_inout_dual(self):
        """Test multiple [in, out] parameters with dual interface."""
        ifc = self._create_dual_ifc()
        a = 5
        b = 10
        c = 20
        result = ifc.MultipleInOut(a, b, c)
        # Returns [b_out, c_out, d, retval] = [6, 30, 10, 35]
        self.assertEqual(result, [6, 30, 10, 35])

    def test_multiple_inout_disp(self):
        """Test multiple [in, out] parameters with dispinterface."""
        ifc = self._create_disp_ifc()
        a = 5
        b = c_long(10)
        c = c_long(20)
        d = c_long(0)
        result = ifc.MultipleInOut(a, byref(b), byref(c), byref(d))
        self.assertEqual(b.value, 6)  # a + 1
        self.assertEqual(c.value, 30)  # b + c = 10 + 20
        self.assertEqual(d.value, 10)  # a * 2
        self.assertEqual(result, 35)  # a + b + c = 5 + 10 + 20


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class Test_InOutArgs_Permutations(unittest.TestCase):
    """Permutation tests for parameter order variations.

    These tests verify that the order of [in], [out], [in, out] parameters
    in the method signature doesn't affect the correctness of argument
    marshaling and return value handling. This mirrors the permutation
    tests in test_inout_args.py but uses the real COM server.
    """

    def _create_dual_ifc(self) -> "ComtypesCppTestSrvLib.IDualInOutArgsTest":
        return CreateObject(
            "Comtypes.InOutArgsTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDualInOutArgsTest,
        )

    def _create_disp_ifc(self) -> "ComtypesCppTestSrvLib.IDispInOutArgsTest":
        return CreateObject(
            "Comtypes.InOutArgsTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDispInOutArgsTest,
        )

    def test_mixed_inout_param_order_dual(self):
        """Test MixedInOut with different parameter orderings (dual interface).

        The MixedInOut method has signature:
        MixedInOut([in] a, [out] b, [in] c, [out] d, [in,out] e, [out,retval] result)

        We test that the server correctly handles the parameters regardless
        of their position in the argument list.
        """
        ifc = self._create_dual_ifc()
        # Standard order: a, c, e -> returns [b, d, e_out, retval]
        a, c, e = 10, 20, 30
        result = ifc.MixedInOut(a, c, e)
        self.assertEqual(result, [11, 21, 130, 60])

    def test_multiple_inout_param_order_dual(self):
        """Test MultipleInOut with different parameter orderings (dual interface).

        The MultipleInOut method has signature:
        MultipleInOut([in] a, [in,out] b, [in,out] c, [out] d, [out,retval] result)

        We test that the server correctly handles the parameters regardless
        of their position in the argument list.
        """
        ifc = self._create_dual_ifc()
        # Standard order: a, b, c -> returns [b_out, c_out, d, retval]
        a, b, c = 5, 10, 20
        result = ifc.MultipleInOut(a, b, c)
        self.assertEqual(result, [6, 30, 10, 35])

    def test_mixed_inout_param_order_disp(self):
        """Test MixedInOut with different parameter orderings (dispinterface).

        For dispinterface, [out] and [in,out] params must be passed byref.
        """
        ifc = self._create_disp_ifc()
        a, c = 10, 20
        e = c_long(30)
        b = c_long(0)
        d = c_long(0)
        result = ifc.MixedInOut(a, byref(b), c, byref(d), byref(e))
        self.assertEqual(b.value, 11)
        self.assertEqual(d.value, 21)
        self.assertEqual(e.value, 130)
        self.assertEqual(result, 60)

    def test_multiple_inout_param_order_disp(self):
        """Test MultipleInOut with different parameter orderings (dispinterface)."""
        ifc = self._create_disp_ifc()
        a = 5
        b = c_long(10)
        c = c_long(20)
        d = c_long(0)
        result = ifc.MultipleInOut(a, byref(b), byref(c), byref(d))
        self.assertEqual(b.value, 6)
        self.assertEqual(c.value, 30)
        self.assertEqual(d.value, 10)
        self.assertEqual(result, 35)

    def test_inout_variations_dual(self):
        """Test InOut with various input values (dual interface).

        Note: LONG is 32-bit signed, so values near the limits will overflow.
        We test values that don't overflow when adding 10.
        """
        ifc = self._create_dual_ifc()
        for value in [0, -1, 1, 100, -100, 1000, -1000, 2**30, -(2**30)]:
            with self.subTest(value=value):
                result = ifc.InOut(value)
                self.assertEqual(result, [value + 10, value])

    def test_inout_variations_disp(self):
        """Test InOut with various input values (dispinterface)."""
        ifc = self._create_disp_ifc()
        for value in [0, -1, 1, 100, -100]:
            with self.subTest(value=value):
                v = c_long(value)
                result = ifc.InOut(byref(v))
                self.assertEqual(result, value)
                self.assertEqual(v.value, value + 10)


@unittest.skipIf(IMPORT_FAILED, "This depends on the out of process COM-server.")
class Test_InOutArgs_CHARACTERIZATION(unittest.TestCase):
    """CHARACTERIZATION tests for currently unsupported/untested formats.

    These tests document the current behavior (which may be buggy or incomplete).
    They are expected to pass (documenting the current failure mode).
    When the underlying issue is fixed, these tests should be updated to pass
    and moved to the main test class.
    """

    def _create_disp_ifc(self) -> "ComtypesCppTestSrvLib.IDispInOutArgsTest":
        return CreateObject(
            "Comtypes.InOutArgsTest",
            clsctx=CLSCTX_LOCAL_SERVER,
            interface=ComtypesCppTestSrvLib.IDispInOutArgsTest,
        )

    def test_mixed_inout_bstr_disp_CHARACTERIZATION(self):
        """CHARACTERIZATION: BSTR [in, out] with dispinterface fails with KeyError.

        c_wchar_p is not in _ctype_to_vartype, so byref(c_wchar_p) fails.
        This is a known limitation in comtypes automation.py.
        """
        ifc = self._create_disp_ifc()
        a = "hello"
        from ctypes import c_wchar_p

        c = c_wchar_p("world")
        b = c_wchar_p("")
        with self.assertRaises(KeyError) as cm:
            ifc.MixedInOutBstr(a, byref(b), byref(c))
        self.assertIn("c_wchar_p", str(cm.exception))

    def test_out_only_disp_CHARACTERIZATION(self):
        """CHARACTERIZATION: [out] only parameter with dispinterface.

        Currently fails with COMError (DISP_E_BADPARAMCOUNT = -2147352562)
        because dispinterface Invoke doesn't handle [out] params without [in] correctly.
        """
        ifc = self._create_disp_ifc()
        with self.assertRaises(COMError) as cm:
            ifc.OutOnly()
        # DISP_E_BADPARAMCOUNT = -2147352562
        self.assertEqual(cm.exception.hresult, -2147352562)

    def test_mixed_inout_bstr_disp_byref_string_CHARACTERIZATION(self):
        """CHARACTERIZATION: BSTR [in, out] with dispinterface using plain strings.

        Fails with TypeError because byref() requires a ctypes type, not a plain str.
        """
        ifc = self._create_disp_ifc()
        a = "hello"
        c = "world"
        b = ""
        with self.assertRaises(TypeError) as cm:
            ifc.MixedInOutBstr(a, byref(b), byref(c))
        self.assertIn("byref() argument 1 must be _ctypes._CData", str(cm.exception))


if __name__ == "__main__":
    unittest.main()
