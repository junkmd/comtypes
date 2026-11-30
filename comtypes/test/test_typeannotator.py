import ast
import unittest
from typing import Any

from comtypes.tools import tlbparser, typedesc
from comtypes.tools.codegenerator import typeannotator
from comtypes.tools.tlbparser import (
    BSTR_type,
    HRESULT_type,
    VARIANT_BOOL_type,
    VARIANT_type,
    void_type,
)

iunknown_type = typedesc.ComInterface(
    "IUnknown", None, "{00000000-0000-0000-C000-000000000046}", ["hidden"], None
)
idispatch_type = typedesc.ComInterface(
    "IDispatch",
    iunknown_type,
    "{00020400-0000-0000-C000-000000000046}",
    ["restricted"],
    None,
)


class Test_AvoidUsingKeywords(unittest.TestCase):
    def _create_typedesc_disp_interface(self) -> typedesc.DispInterface:
        guid = "{00000000-0000-0000-0000-000000000000}"
        itf = typedesc.DispInterface("IDispDerived", idispatch_type, guid, [], None)
        ham = typedesc.DispProperty(0, "ham", BSTR_type, ["readonly"], None)
        bacon = typedesc.DispMethod(
            472, 1, "bacon", VARIANT_BOOL_type, ["hidden"], "bacon's \\ help"
        )
        bacon.add_argument(VARIANT_type, "and", ["in"], None)
        bacon.add_argument(VARIANT_type, "foo", ["in"], None)
        get_spam = typedesc.DispMethod(
            6, 2, "spam", VARIANT_type, ["propget"], "spam help"
        )
        get_spam.add_argument(VARIANT_type, "arg1", ["in", "optional"], None)
        put_spam = typedesc.DispMethod(
            6, 4, "spam", void_type, ["propput"], "spam setter"
        )
        put_spam.add_argument(VARIANT_type, "arg1", ["in", "optional"], None)
        put_spam.add_argument(VARIANT_type, "arg2", ["in"], None)
        except_ = typedesc.DispProperty(1, "except", BSTR_type, ["readonly"], "help")
        raise_ = typedesc.DispMethod(
            474, 1, "raise", VARIANT_BOOL_type, ["hidden"], None
        )
        raise_.add_argument(VARIANT_type, "foo", ["in"], None)
        raise_.add_argument(VARIANT_type, "bar", ["in", "optional"], None)
        get_def = typedesc.DispMethod(8, 2, "def", VARIANT_type, ["propget"], None)
        get_def.add_argument(VARIANT_type, "arg1", ["in", "optional"], None)
        put_def = typedesc.DispMethod(8, 4, "def", void_type, ["propput"], None)
        put_def.add_argument(VARIANT_type, "arg1", ["in", "optional"], None)
        put_def.add_argument(VARIANT_type, "arg2", ["in"], None)
        egg = typedesc.DispMethod(643, 1, "egg", VARIANT_BOOL_type, [], None)
        for m in [
            ham,
            bacon,
            get_spam,
            put_spam,
            except_,
            raise_,
            get_def,
            put_def,
            egg,
        ]:
            itf.add_member(m)
        return itf

    def test_disp_interface(self):
        itf = self._create_typedesc_disp_interface()
        expected = (
            "        @property  # dispprop\n"
            "        def ham(self) -> hints.Incomplete: ...\n"
            "        pass  # @property  # dispprop\n"
            '        pass  # avoid using a keyword for def except(self) -> hints.Incomplete: """help"""; ...\n'  # noqa
            '        def bacon(self, *args: hints.Any, **kwargs: hints.Any) -> hints.Incomplete: """bacon\'s \\\\ help"""; ...\n'  # noqa
            '        def _get_spam(self, arg1: hints.Incomplete = ..., /) -> hints.Incomplete: """spam help"""; ...\n'  # noqa
            "        def _set_spam(self, arg1: hints.Incomplete = ..., /, *args: hints.Unpack[tuple[hints.Incomplete]]) -> hints.Incomplete: ...\n"  # noqa
            '        spam = hints.named_property(\'spam\', _get_spam, _set_spam); """spam help"""\n'
            "        pass  # avoid using a keyword for def raise(self, foo: hints.Incomplete, bar: hints.Incomplete = ..., /) -> hints.Incomplete: ...\n"  # noqa
            "        def _get_def(self, arg1: hints.Incomplete = ..., /) -> hints.Incomplete: ...\n"  # noqa
            "        def _set_def(self, arg1: hints.Incomplete = ..., /, *args: hints.Unpack[tuple[hints.Incomplete]]) -> hints.Incomplete: ...\n"  # noqa
            "        pass  # avoid using a keyword for def = hints.named_property('def', _get_def, _set_def)\n"  # noqa
            "        def egg(self) -> hints.Incomplete: ..."  # noqa
        )
        self.assertEqual(
            expected, typeannotator.DispInterfaceMembersAnnotator(itf).generate()
        )

    def test_valid_syntax_dispmethods(self):
        itf = self._create_typedesc_disp_interface()
        definition = "\n".join(
            (
                "class ISomeInterface(IDispatch):",
                "    if TYPE_CHECKING:",
                f"{typeannotator.DispInterfaceMembersAnnotator(itf).generate()}",
            )
        )
        ast.parse(definition, mode="exec")

    def _create_typedesc_com_interface(self) -> typedesc.ComInterface:
        guid = "{00000000-0000-0000-0000-000000000000}"
        itf = typedesc.ComInterface(
            "IUnkDerived", iunknown_type, guid, ["hidden"], None
        )
        spam = typedesc.ComMethod(
            2, 1610678269, "spam", HRESULT_type, ["propget"], None
        )
        get_ham = typedesc.ComMethod(
            2, 1610678270, "ham", HRESULT_type, ["propget"], "ham help"
        )
        put_ham = typedesc.ComMethod(
            4, 1610678270, "ham", HRESULT_type, ["propput"], "ham setter"
        )
        put_ham.add_argument(VARIANT_type, "arg1", ["in"], None)
        bacon = typedesc.ComMethod(
            1, 1610678271, "bacon", HRESULT_type, [], "bacon's \\ help"
        )
        bacon.add_argument(VARIANT_type, "foo", ["in"], None)
        bacon.add_argument(VARIANT_type, "or", ["in"], None)
        global_ = typedesc.ComMethod(
            2, 1610678272, "global", HRESULT_type, ["propget"], None
        )
        get_class = typedesc.ComMethod(
            2, 1610678273, "class", HRESULT_type, ["propget"], None
        )
        get_class.add_argument(VARIANT_type, "arg1", ["in"], None)
        put_class = typedesc.ComMethod(
            4, 1610678273, "class", HRESULT_type, ["propput"], None
        )
        put_class.add_argument(VARIANT_type, "arg1", ["in", "optional"], None)
        put_class.add_argument(VARIANT_type, "arg2", ["in"], None)
        pass_ = typedesc.ComMethod(1, 1610678274, "pass", HRESULT_type, [], None)
        pass_.add_argument(VARIANT_type, "foo", ["in"], None)
        pass_.add_argument(VARIANT_type, "bar", ["in", "optional"], None)
        members = [spam, get_ham, put_ham, bacon, global_, get_class, put_class, pass_]
        itf.extend_members(members)
        return itf

    def test_com_interface(self):
        itf = self._create_typedesc_com_interface()
        expected = (
            "        def _get_spam(self) -> hints.Hresult: ...\n"
            "        spam = hints.normal_property(_get_spam)\n"
            '        def _get_ham(self) -> hints.Hresult: """ham help"""; ...\n'
            "        def _set_ham(self, arg1: hints.Incomplete) -> hints.Hresult: ...\n"
            '        ham = hints.normal_property(_get_ham, _set_ham); """ham help"""\n'
            '        def bacon(self, *args: hints.Any, **kwargs: hints.Any) -> hints.Hresult: """bacon\'s \\\\ help"""; ...\n'  # noqa
            "        def _get_global(self) -> hints.Hresult: ...\n"
            "        pass  # avoid using a keyword for global = hints.normal_property(_get_global)\n"  # noqa
            "        def _get_class(self, arg1: hints.Incomplete) -> hints.Hresult: ...\n"
            "        def _set_class(self, arg1: hints.Incomplete = ..., /, *args: hints.Unpack[tuple[hints.Incomplete]]) -> hints.Hresult: ...\n"  # noqa
            "        pass  # avoid using a keyword for class = hints.named_property('class', _get_class, _set_class)\n"  # noqa
            "        pass  # avoid using a keyword for def pass(self, foo: hints.Incomplete, bar: hints.Incomplete = ...) -> hints.Hresult: ..."  # noqa
        )
        self.assertEqual(
            expected, typeannotator.ComInterfaceMembersAnnotator(itf).generate()
        )

    def test_valid_syntax_commethods(self):
        itf = self._create_typedesc_com_interface()
        definition = "\n".join(
            (
                "class ISomeInterface(IUnknown):",
                "    if TYPE_CHECKING:",
                f"{typeannotator.ComInterfaceMembersAnnotator(itf).generate()}",
            )
        )
        ast.parse(definition, mode="exec")


class Test_StructureFieldAnnotator(unittest.TestCase):
    def _create_structure(
        self, name: str, fields: list[tuple[str, Any]]
    ) -> typedesc.Structure:
        """Create a structure with the given fields."""
        struct = typedesc.Structure(name, align=8, size=64)
        for field_name, field_type in fields:
            field = typedesc.Field(field_name, field_type, bits=None, offset=0)
            struct.add_member(field)
        return struct

    def test_valid_syntax(self):
        """Test that generated annotations for all field types are valid Python syntax."""
        # Create a nested structure for testing
        inner_struct = self._create_structure(
            "InnerStruct", [("value", tlbparser.int_type)]
        )
        # Create an enumeration for testing
        enum = typedesc.Enumeration("TestEnum", size=32, align=32)
        enum.add_value(typedesc.EnumValue("VALUE1", 1, enum))
        enum.add_value(typedesc.EnumValue("VALUE2", 2, enum))
        # Create typedefs for testing
        my_int = typedesc.Typedef("MyInt", tlbparser.int_type)
        my_int_ptr = typedesc.Typedef("MyIntPtr", tlbparser.PTR(tlbparser.int_type))
        my_struct = typedesc.Typedef(
            "MyStruct", typedesc.Structure("Inner", align=8, size=32)
        )
        # Create a CoClass with a default interface
        coclass = typedesc.CoClass(
            "MyCoClass", "{00000000-0000-0000-0000-000000000001}", [], None, None
        )
        coclass.add_interface(iunknown_type, 0)

        # Create a structure with all field types
        struct = self._create_structure(
            "TestSyntaxStruct",
            [
                # Integer types
                ("tag", tlbparser.int_type),
                ("count", tlbparser.long_type),
                ("flags", tlbparser.ulong_type),
                ("value", tlbparser.longlong_type),
                # Float types
                ("ratio", tlbparser.float_type),
                ("precision", tlbparser.double_type),
                # Character types
                ("letter", tlbparser.char_type),
                ("wletter", tlbparser.wchar_t_type),
                # Pointer to COM interface
                ("unk", tlbparser.PTR(iunknown_type)),
                ("disp", tlbparser.PTR(idispatch_type)),
                # Pointer to fundamental
                ("int_ptr", tlbparser.PTR(tlbparser.int_type)),
                ("wchar_ptr", tlbparser.PTR(tlbparser.wchar_t_type)),
                # Nested structure
                ("inner", inner_struct),
                # Enumeration
                ("status", enum),
                # Keyword field names
                ("class", tlbparser.int_type),  # 'class' is a keyword
                ("def", tlbparser.long_type),  # 'def' is a keyword
                ("for", tlbparser.short_type),  # 'for' is a keyword
                # Void pointer
                ("data", tlbparser.PTR(tlbparser.void_type)),
                # C-style arrays (ArrayType)
                ("int_array", typedesc.ArrayType(tlbparser.int_type, 0, 9)),  # int[10]
                (
                    "nested_array",
                    typedesc.ArrayType(
                        typedesc.ArrayType(tlbparser.short_type, 0, 1), 0, 2
                    ),
                ),  # short[3][2]
                # SAFEARRAY (SAFEARRAYType)
                ("int_safearray", typedesc.SAFEARRAYType(tlbparser.int_type)),
                ("bstr_safearray", typedesc.SAFEARRAYType(tlbparser.BSTR_type)),
                # Typedef fields
                ("my_int", my_int),
                ("my_int_ptr", my_int_ptr),
                ("my_struct", my_struct),
                # CoClass field
                ("coclass_field", coclass),
                # Direct interface fields (not pointers)
                ("com_itf", iunknown_type),
                ("disp_itf", idispatch_type),
            ],
        )
        expected = (
            "    if TYPE_CHECKING:  # fields\n"
            "        tag: hints.CField[c_int, int, c_int | int]\n"
            "        count: hints.CField[c_long, int, c_long | int]\n"
            "        flags: hints.CField[c_ulong, int, c_ulong | int]\n"
            "        value: hints.CField[c_longlong, int, c_longlong | int]\n"
            "        ratio: hints.CField[c_float, float, c_float | float]\n"
            "        precision: hints.CField[c_double, float, c_double | float]\n"
            "        letter: hints.CField[c_char, bytes, c_char | bytes]\n"
            "        wletter: hints.CField[c_wchar, str, c_wchar | str]\n"
            "        unk: hints.CField[hints.PTR['IUnknown'], 'IUnknown', 'IUnknown']\n"
            "        disp: hints.CField[hints.PTR['IDispatch'], 'IDispatch', 'IDispatch']\n"
            "        int_ptr: hints.CField[hints.PTR[c_int], int, c_int | int]\n"
            "        wchar_ptr: hints.CField[hints.PTR[c_wchar], str, c_wchar | str]\n"
            "        inner: hints.CField[InnerStruct, InnerStruct, InnerStruct]\n"
            "        status: hints.CField[TestEnum, int, TestEnum | int]\n"
            "        # avoid using a keyword; class: hints.CField[c_int, int, c_int | int]\n"
            "        # avoid using a keyword; def: hints.CField[c_long, int, c_long | int]\n"
            "        # avoid using a keyword; for: hints.CField[c_short, int, c_short | int]\n"
            "        data: hints.CField[hints.Incomplete, hints.Incomplete, hints.Incomplete]\n"
            "        int_array: hints.CField[hints.CArrayType[c_int], Sequence[int], Sequence[c_int | int]]\n"
            "        nested_array: hints.CField[hints.CArrayType[hints.CArrayType[c_short]], Sequence[Sequence[int]], Sequence[Sequence[c_short | int]]]\n"
            "        int_safearray: hints.CField[hints.LP_SAFEARRAY[c_int], Sequence[int], Sequence[c_int | int]]\n"
            "        bstr_safearray: hints.CField[hints.LP_SAFEARRAY[hints.PTR[c_wchar]], Sequence[str], Sequence[c_wchar | str]]\n"
            "        my_int: hints.CField[c_int, int, c_int | int]\n"
            "        my_int_ptr: hints.CField[hints.PTR[c_int], int, c_int | int]\n"
            "        my_struct: hints.CField[Inner, Inner, Inner]\n"
            "        coclass_field: hints.CField[hints.Annotated['IUnknown', hints.FirstComItfOf['MyCoClass']], 'IUnknown', 'IUnknown']\n"
            "        com_itf: hints.CField['IUnknown', 'IUnknown', 'IUnknown']\n"
            "        disp_itf: hints.CField['IDispatch', 'IDispatch', 'IDispatch']"
        )
        self.assertEqual(expected, typeannotator.FieldAnnotator(struct).generate())
        ast.parse(f"class TestSyntaxStruct(Structure):\n{expected}", mode="exec")
