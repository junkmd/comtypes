# Characterization tests for the code generator, using synthetic type
# descriptions instead of a real type library.
#
# These tests pin down the current behaviour of the generated wrapper
# and friendly module code, including the known name-collision
# behaviour: the generated module is a single namespace, so when two
# descriptions from different COM scopes share a name, one definition
# silently overwrites the other.  They are the regression anchor for
# future work on scoped namespaces in generated modules; when that
# work changes the collision behaviour, these tests should be updated
# deliberately, not incidentally.
#
# The order in which items are generated depends on set iteration, so
# assertions are order-independent: they check that expected
# definitions are present in the generated code and that the executed
# module namespace holds the expected objects.
import ctypes
import sys
import types
import unittest

from comtypes.tools import typedesc
from comtypes.tools.codegenerator import CodeGenerator


def _enumeration(name, members):
    enum = typedesc.Enumeration(name, 32, 32)
    for member_name, value in members:
        enum.add_value(typedesc.EnumValue(member_name, value, enum))
    return enum


def _generate(items):
    """Generate wrapper and friendly code for synthetic type descriptions."""
    codegen = CodeGenerator()
    wrapper_code = codegen.generate_wrapper_code(items, filename=None)
    friendly_code = codegen.generate_friendly_code("_synthetic_wrapper")
    return wrapper_code, friendly_code


def _exec_wrapper(wrapper_code):
    namespace = {}
    exec(wrapper_code, namespace)
    return namespace


def _exec_friendly(wrapper_code, friendly_code):
    wrapper_module = types.ModuleType("_synthetic_wrapper")
    exec(wrapper_code, wrapper_module.__dict__)
    sys.modules["_synthetic_wrapper"] = wrapper_module
    try:
        namespace = {}
        exec(friendly_code, namespace)
        return namespace
    finally:
        del sys.modules["_synthetic_wrapper"]


class Test_GeneratedWrapperModule(unittest.TestCase):
    def test_no_name_collisions(self):
        int_type = typedesc.FundamentalType("int", 32, 32)
        point = typedesc.Structure("Point", 32, 64)
        point.add_member(typedesc.Field("x", int_type, None, 0))
        point.add_member(typedesc.Field("y", int_type, None, 32))
        items = [
            typedesc.TypeLib(
                "SyntheticLib", "{00000000-0000-0000-0000-000000000001}", 1, 0
            ),
            _enumeration("Color", [("Red", 1), ("Green", 2)]),
            typedesc.Constant("Answer", int_type, 42, None),
            typedesc.Typedef("MyInt", int_type),
            point,
        ]
        wrapper_code, _ = _generate(items)
        for definition in [
            "class Library(object):",
            "# values for enumeration 'Color'",
            "Red = 1",
            "Green = 2",
            "Color = c_int  # enum",
            "Answer = 42  # Constant c_int",
            "MyInt = c_int",
            "class Point(Structure):",
        ]:
            self.assertIn(definition, wrapper_code)
        namespace = _exec_wrapper(wrapper_code)
        self.assertEqual(
            namespace["Library"]._reg_typelib_,
            ("{00000000-0000-0000-0000-000000000001}", 1, 0),
        )
        self.assertEqual(namespace["Red"], 1)
        self.assertEqual(namespace["Green"], 2)
        self.assertIs(namespace["Color"], ctypes.c_int)
        self.assertEqual(namespace["Answer"], 42)
        self.assertIs(namespace["MyInt"], ctypes.c_int)
        point_instance = namespace["Point"](3, 4)
        self.assertEqual((point_instance.x, point_instance.y), (3, 4))
        for name in ["Library", "Color", "Red", "Answer", "MyInt", "Point"]:
            self.assertIn(name, namespace["__all__"])


class Test_NameCollisions(unittest.TestCase):
    def test_enum_member_named_like_the_enum(self):
        # The member constant is emitted first and then overwritten by
        # the c_int alias of the enumeration itself, so the member
        # value is not reachable from the wrapper module.  The
        # friendly module keeps it as a class attribute.
        items = [_enumeration("Foo", [("Foo", 1), ("Bar", 2)])]
        wrapper_code, friendly_code = _generate(items)
        self.assertIn("Foo = 1", wrapper_code)
        self.assertIn("Foo = c_int  # enum", wrapper_code)
        namespace = _exec_wrapper(wrapper_code)
        self.assertIs(namespace["Foo"], ctypes.c_int)
        self.assertEqual(namespace["Bar"], 2)
        friendly_namespace = _exec_friendly(wrapper_code, friendly_code)
        self.assertEqual(friendly_namespace["Foo"].Foo, 1)
        self.assertEqual(friendly_namespace["Foo"].Bar, 2)

    def test_same_member_name_in_different_enums(self):
        # Both member constants are emitted into the single module
        # namespace, so only one of them is reachable.  Which one
        # wins depends on the generation order, which is not stable.
        # The friendly module scopes members to their enum class.
        items = [
            _enumeration("Foo", [("Same", 1)]),
            _enumeration("Bar", [("Same", 2)]),
        ]
        wrapper_code, friendly_code = _generate(items)
        self.assertIn("Same = 1", wrapper_code)
        self.assertIn("Same = 2", wrapper_code)
        namespace = _exec_wrapper(wrapper_code)
        self.assertIn(namespace["Same"], (1, 2))
        friendly_namespace = _exec_friendly(wrapper_code, friendly_code)
        self.assertEqual(friendly_namespace["Foo"].Same, 1)
        self.assertEqual(friendly_namespace["Bar"].Same, 2)

    def test_enum_member_named_like_a_module_constant(self):
        # Enum member constants are emitted before the rest of the
        # module body, so a module constant with the same name
        # overwrites the member constant in the wrapper module.
        int_type = typedesc.FundamentalType("int", 32, 32)
        items = [
            _enumeration("Foo", [("Shared", 1)]),
            typedesc.Constant("Shared", int_type, 42, None),
        ]
        wrapper_code, _ = _generate(items)
        self.assertIn("Shared = 1", wrapper_code)
        self.assertIn("Shared = 42  # Constant c_int", wrapper_code)
        namespace = _exec_wrapper(wrapper_code)
        self.assertEqual(namespace["Shared"], 42)


class Test_ProvenanceFields(unittest.TestCase):
    # The parser records where a description came from: the module
    # containing a constant and the TYPEKIND of an external symbol.
    # The fields default to None so existing constructor calls keep
    # working, and they do not affect the generated code yet.
    def test_constant_module_name(self):
        int_type = typedesc.FundamentalType("int", 32, 32)
        constant = typedesc.Constant("Answer", int_type, 42, None)
        self.assertIsNone(constant.module_name)
        constant = typedesc.Constant("Answer", int_type, 42, None, "MyModule")
        self.assertEqual(constant.module_name, "MyModule")

    def test_external_typekind(self):
        external = typedesc.External(object(), "Foo", 32, 32)
        self.assertIsNone(external.typekind)
        # TKIND_INTERFACE = 3
        external = typedesc.External(object(), "Foo", 32, 32, None, 3)
        self.assertEqual(external.typekind, 3)


if __name__ == "__main__":
    unittest.main()
