import sys
import unittest as ut
from ctypes import c_int, c_long

# `_midlSAFEARRAY` is private, but comparing the two spellings is the
# point of this test.
from comtypes.automation import (
    LP_SAFEARRAY,
    VARIANT,
    _midlSAFEARRAY,  # pyright: ignore[reportPrivateUsage]
)

if sys.version_info >= (3, 11):
    from typing import assert_type
else:
    from typing_extensions import assert_type


def _accepts_c_int_array(a: LP_SAFEARRAY[c_int]) -> None:
    pass


def _accepts_variant_array(a: "LP_SAFEARRAY[VARIANT]") -> None:
    pass


class TestLP_SAFEARRAY(ut.TestCase):
    def test(self):
        # Both spellings produce the same type, so both are accepted
        # where `LP_SAFEARRAY[c_int]` is annotated.
        _accepts_c_int_array(_midlSAFEARRAY(c_int).create([c_int(1)]))
        _accepts_c_int_array(LP_SAFEARRAY[c_int].create([c_int(1)]))
        _accepts_c_int_array(LP_SAFEARRAY[c_int].create_rectangular([[1, 2], [3, 4]]))
        assert_type(LP_SAFEARRAY[c_long].create([c_long(1)]), LP_SAFEARRAY[c_long])
        assert_type(
            LP_SAFEARRAY[c_long].create_rectangular([[1]]),
            LP_SAFEARRAY[c_long],
        )
        assert_type(_midlSAFEARRAY(c_long), type[LP_SAFEARRAY[c_long]])
        # `VARIANT` elements are plain Python values.
        _accepts_variant_array(LP_SAFEARRAY[VARIANT].create([1, "two", None]))
        _accepts_variant_array(_midlSAFEARRAY(VARIANT).create([1, "two"]))
        # At runtime the subscript returns the identical type object.
        self.assertIs(LP_SAFEARRAY[c_long], _midlSAFEARRAY(c_long))
        sa = LP_SAFEARRAY[c_long].create([c_long(1), c_long(2)])
        self.assertEqual(sa.unpack(), (1, 2))
        # Typed arrays are instances of the untyped pointer type.
        self.assertIsInstance(sa, LP_SAFEARRAY)
        self.assertTrue(issubclass(LP_SAFEARRAY[c_long], LP_SAFEARRAY))  # pyright: ignore[reportUnnecessaryIsInstance]

    def test_rejected(self):
        # Without a type argument there is no element type to create
        # from. pyright and ty flag the bare `create` call; mypy
        # infers the element type from the argument and does not, so
        # only per-checker ignores are used here. At runtime the
        # attribute does not exist on the untyped pointer type.
        with self.assertRaises(AttributeError):
            LP_SAFEARRAY.create([c_int(1)])  # pyright: ignore[reportArgumentType]  # ty: ignore[no-matching-overload]
        # The element type is invariant: an array of another element
        # type is not accepted where `LP_SAFEARRAY[c_int]` is
        # annotated, and elements must match the subscript.
        _accepts_c_int_array(LP_SAFEARRAY[c_long].create([c_long(1)]))  # type: ignore
        _accepts_c_int_array(LP_SAFEARRAY[VARIANT].create([1]))  # type: ignore
        LP_SAFEARRAY[c_int].create([c_long(1)])  # type: ignore
        # The subscript must be a ctypes type, statically and at
        # runtime.
        with self.assertRaises(TypeError):
            LP_SAFEARRAY[int]  # type: ignore
        # A typed pointer type cannot be subscripted again.
        with self.assertRaises(TypeError):
            LP_SAFEARRAY[c_int][c_long]  # pyright: ignore[reportInvalidTypeArguments]  # ty: ignore[not-subscriptable]
