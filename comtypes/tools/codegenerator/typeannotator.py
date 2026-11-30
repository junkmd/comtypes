import abc
import keyword
from collections.abc import Iterable, Iterator, Sequence
from typing import Any, Generic, Protocol, TypeVar

from comtypes.tools import tlbparser, typedesc
from comtypes.tools.codegenerator.helpers import TypeNamer, get_real_type


class _MethodTypeDesc(Protocol):
    arguments: list[tuple[Any, str, list[str], Any | None]]
    idlflags: list[str]
    name: str
    doc: str | None


_T_MTD = TypeVar("_T_MTD", bound=_MethodTypeDesc)


class _MethodAnnotator(abc.ABC, Generic[_T_MTD]):
    def __init__(self, method: _T_MTD) -> None:
        self.method = method

    def is_put_or_putref(self) -> bool:
        return "propput" in self.method.idlflags or "propputref" in self.method.idlflags

    @property
    def inarg_specs(self) -> Sequence[tuple[Any, str, Any | None]]:
        index = 0
        result = []
        for typ, name, flags, default in self.method.arguments:
            if "in" in flags and "lcid" not in flags or not flags:
                index += 1
                if "optional" in flags:
                    default = ...
                result.append((typ, (name or f"__arg{index}"), default))
        return result

    @abc.abstractmethod
    def getvalue(self, name: str) -> str: ...


_CatMths = tuple[  # categorized methods
    str, _T_MTD | None, _T_MTD | None, _T_MTD | None, _T_MTD | None
]


class _MethodsAnnotator(abc.ABC, Generic[_T_MTD]):
    def __init__(self) -> None:
        self.data: list[str] = []

    @abc.abstractmethod
    def to_method_annotator(self, method: _T_MTD) -> _MethodAnnotator[_T_MTD]: ...

    def _iter_methods(self, members: Iterable[_T_MTD]) -> Iterator[_CatMths[_T_MTD]]:
        methods: dict[str, list[_T_MTD | None]] = {}
        MTH = 0
        GET = 1
        PUT = 2
        PUTREF = 3
        for mem in members:
            if "propget" in mem.idlflags:
                methods.setdefault(mem.name, [None] * 4)[GET] = mem
            elif "propput" in mem.idlflags:
                methods.setdefault(mem.name, [None] * 4)[PUT] = mem
            elif "propputref" in mem.idlflags:
                methods.setdefault(mem.name, [None] * 4)[PUTREF] = mem
            else:
                methods.setdefault(mem.name, [None] * 4)[MTH] = mem
        for name, (fmth, fget, fput, fputref) in methods.items():
            yield name, fmth, fget, fput, fputref

    def generate(self, members: Iterable[_T_MTD]) -> str:
        for name, fmth, fget, fput, fputref in self._iter_methods(members):
            if fmth:
                self._gen_method(name, fmth)
            elif fget and not fput and not fputref:
                self._gen_prop_get(name, fget)
            elif fget and fput and not fputref:
                self._gen_prop_get_put(name, fget, fput)
            elif fget and not fput and fputref:
                self._gen_prop_get_putref(name, fget, fputref)
            elif fget and fput and fputref:
                self._gen_prop_get_put_putref(name, fget, fput, fputref)
            elif not fget and fput and not fputref:
                self._gen_prop_put(name, fput)
            elif not fget and not fput and fputref:
                self._gen_prop_putref(name, fputref)
            elif not fget and fput and fputref:
                self._gen_prop_put_putref(name, fput, fputref)
            else:
                self._define_member(f"pass  # what does `{name}` behave?")
            self._patch_dunder(name)
        return "\n".join(f"        {d}" for d in self.data)

    def _patch_dunder(self, name: str) -> None:
        if name == "Count":
            self._define_member(f"__len__ = hints.to_dunder_len({name})")
        if name == "Item":
            self._define_member(f"__call__ = hints.to_dunder_call({name})")
            self._define_member(f"__getitem__ = hints.to_dunder_getitem({name})")
            self._define_member(f"__setitem__ = hints.to_dunder_setitem({name})")
        if name == "_NewEnum":
            self._define_member(f"__iter__ = hints.to_dunder_iter({name})")

    def _define_named_prop(
        self,
        mem_name: str,
        getter: str | None = None,
        setter: str | None = None,
        doc: str | None = None,
    ) -> None:
        if getter and setter:
            content = (
                f"{mem_name} = hints.named_property('{mem_name}', {getter}, {setter})"
            )
        elif getter and not setter:
            content = f"{mem_name} = hints.named_property('{mem_name}', {getter})"
        elif not getter and setter:
            content = f"{mem_name} = hints.named_property('{mem_name}', fset={setter})"
        else:
            return
        if keyword.iskeyword(mem_name):
            content = f"pass  # avoid using a keyword for {content}"
        if doc is not None:
            content = f"{content}; {_to_docstr(doc)}"
        self._define_member(content)

    def _define_normal_prop(
        self,
        mem_name: str,
        getter: str | None = None,
        setter: str | None = None,
        doc: str | None = None,
    ) -> None:
        if getter and setter:
            content = f"{mem_name} = hints.normal_property({getter}, {setter})"
        elif getter and not setter:
            content = f"{mem_name} = hints.normal_property({getter})"
        elif not getter and setter:
            content = f"{mem_name} = hints.normal_property(fset={setter})"
        else:
            return
        if keyword.iskeyword(mem_name):
            content = f"pass  # avoid using a keyword for {content}"
        if doc is not None:
            content = f"{content}; {_to_docstr(doc)}"
        self._define_member(content)

    def _define_member(self, content: str) -> None:
        self.data.append(content)

    def _gen_method(self, name: str, mth: _T_MTD) -> None:
        self._define_member(self.to_method_annotator(mth).getvalue(name))

    def _gen_prop_get(self, name: str, fget: _T_MTD) -> None:
        getter_anno = self.to_method_annotator(fget)
        self._define_member(getter_anno.getvalue(f"_get_{name}"))
        if getter_anno.inarg_specs:
            self._define_named_prop(name, f"_get_{name}", doc=fget.doc)
        else:
            self._define_normal_prop(name, f"_get_{name}", doc=fget.doc)

    def _gen_prop_get_put(self, name: str, fget: _T_MTD, fput: _T_MTD) -> None:
        getter_anno = self.to_method_annotator(fget)
        setter_anno = self.to_method_annotator(fput)
        self._define_member(getter_anno.getvalue(f"_get_{name}"))
        self._define_member(setter_anno.getvalue(f"_set_{name}"))
        if getter_anno.inarg_specs:
            self._define_named_prop(name, f"_get_{name}", f"_set_{name}", doc=fget.doc)
        else:
            self._define_normal_prop(name, f"_get_{name}", f"_set_{name}", doc=fget.doc)

    def _gen_prop_get_putref(self, name: str, fget: _T_MTD, fputref: _T_MTD) -> None:
        getter_anno = self.to_method_annotator(fget)
        setter_anno = self.to_method_annotator(fputref)
        self._define_member(getter_anno.getvalue(f"_get_{name}"))
        self._define_member(setter_anno.getvalue(f"_setref_{name}"))
        if getter_anno.inarg_specs:
            self._define_named_prop(
                name, f"_get_{name}", f"_setref_{name}", doc=fget.doc
            )
        else:
            self._define_normal_prop(
                name, f"_get_{name}", f"_setref_{name}", doc=fget.doc
            )

    def _gen_prop_get_put_putref(
        self, name: str, fget: _T_MTD, fput: _T_MTD, fputref: _T_MTD
    ) -> None:
        getter_anno = self.to_method_annotator(fget)
        put_anno = self.to_method_annotator(fput)
        putref_anno = self.to_method_annotator(fputref)
        self._define_member(getter_anno.getvalue(f"_get_{name}"))
        self._define_member(put_anno.getvalue(f"_set_{name}"))
        self._define_member(putref_anno.getvalue(f"_setref_{name}"))
        setter = f"hints.put_or_putref(_set_{name}, _setref_{name})"
        if getter_anno.inarg_specs:
            self._define_named_prop(name, f"_get_{name}", setter, doc=fget.doc)
        else:
            self._define_normal_prop(name, f"_get_{name}", setter, doc=fget.doc)

    def _gen_prop_put(self, name: str, fput: _T_MTD) -> None:
        setter_anno = self.to_method_annotator(fput)
        self._define_member(setter_anno.getvalue(f"_set_{name}"))
        if len(setter_anno.inarg_specs) >= 2:
            self._define_named_prop(name, setter=f"_set_{name}")
        else:
            self._define_normal_prop(name, setter=f"_set_{name}")

    def _gen_prop_putref(self, name: str, fputref: _T_MTD) -> None:
        setter_anno = self.to_method_annotator(fputref)
        self._define_member(setter_anno.getvalue(f"_setref_{name}"))
        if len(setter_anno.inarg_specs) >= 2:
            self._define_named_prop(name, setter=f"_setref_{name}")
        else:
            self._define_normal_prop(name, setter=f"_setref_{name}")

    def _gen_prop_put_putref(self, name: str, fput: _T_MTD, fputref: _T_MTD) -> None:
        put_anno = self.to_method_annotator(fput)
        putref_anno = self.to_method_annotator(fputref)
        self._define_member(put_anno.getvalue(f"_set_{name}"))
        self._define_member(putref_anno.getvalue(f"_setref_{name}"))
        setter = f"hints.put_or_putref(_set_{name}, _setref_{name})"
        if len(put_anno.inarg_specs) >= 2:
            self._define_named_prop(name, setter=setter)
        else:
            self._define_normal_prop(name, setter=setter)


def _to_outtype(typ: Any) -> str:
    if isinstance(typ, typedesc.PointerType):
        return _to_outtype(typ.typ)
    elif isinstance(typ, typedesc.DispInterface):
        return f"'{typ.name}'"
    elif isinstance(typ, typedesc.ComInterface):
        return f"'{typ.name}'"
    elif isinstance(typ, typedesc.CoClass):
        impl, _ = typedesc.groupby_impltypeflags(typ.interfaces)
        if impl:
            meta = f"hints.FirstComItfOf['{typ.name}']"
            return f"hints.Annotated[{_to_outtype(impl[0])}, {meta}]"
    return "hints.Incomplete"


def _generate_trailing_params(specs: Sequence[tuple[Any, str, Any | None]]) -> str:
    """Generates a type hint for variadic positional arguments.

    This is for cases where required parameters follow optional ones, which is
    not directly representable in Python's syntax. This pattern typically
    occurs in COM `propput` or `propputref` methods that take multiple
    arguments, corresponding to assignments like `obj.prop[a, b] = value`.
    """
    params = f"tuple[{', '.join(('hints.Incomplete',) * len(specs))}]"
    return f"*args: hints.Unpack[{params}]"


def _to_docstr(doc: str) -> str:
    return '"""' + doc.replace("\\", "\\\\").replace('"', '\\"') + '"""'


class ComMethodAnnotator(_MethodAnnotator[typedesc.ComMethod]):
    def _iter_outarg_specs(self) -> Iterator[tuple[Any, str]]:
        for typ, name, flags, _ in self.method.arguments:
            if "out" in flags:
                yield typ, name

    def getvalue(self, name: str) -> str:
        specs = self.inarg_specs
        inargs = []
        has_optional = False
        for i, (_, argname, default) in enumerate(specs):
            if keyword.iskeyword(argname):
                inargs = ["*args: hints.Any", "**kwargs: hints.Any"]
                break
            if default is None:
                if has_optional:
                    # Required parameters are positioned after optional ones.
                    # This likely indicates a named propput or named propputref
                    # assignment in the form of `obj.prop[...] = ...`.
                    # HACK: Something that goes into this conditional branch
                    #       should be a special callback.
                    inargs.append("/")
                    inargs.append(_generate_trailing_params(specs[i:]))
                    break
                inargs.append(f"{argname}: hints.Incomplete")
            else:
                inargs.append(f"{argname}: hints.Incomplete = ...")
                has_optional = True
        outargs = [_to_outtype(ot) for ot, _ in self._iter_outarg_specs()]
        if not outargs:
            out = "hints.Hresult"
        elif len(outargs) == 1:
            out = outargs[0]
        else:
            out = "tuple[" + ", ".join(outargs) + "]"
        in_ = ("self, " + ", ".join(inargs)) if inargs else "self"
        if self.method.doc is not None and not self.is_put_or_putref():
            content = f"def {name}({in_}) -> {out}: {_to_docstr(self.method.doc)}; ..."
        else:
            content = f"def {name}({in_}) -> {out}: ..."
        if keyword.iskeyword(name):
            content = f"pass  # avoid using a keyword for {content}"
        return content


class ComMethodsAnnotator(_MethodsAnnotator[typedesc.ComMethod]):
    def to_method_annotator(self, m: typedesc.ComMethod) -> ComMethodAnnotator:
        return ComMethodAnnotator(m)


class ComInterfaceMembersAnnotator:
    def __init__(self, itf: typedesc.ComInterface):
        self.itf = itf

    def generate(self) -> str:
        return ComMethodsAnnotator().generate(self.itf.members)


class DispMethodAnnotator(_MethodAnnotator[typedesc.DispMethod]):
    def getvalue(self, name: str) -> str:
        specs = self.inarg_specs
        inargs = []
        has_optional = False
        # NOTE: Since named parameters are not yet implemented, all arguments
        #       for the dispmethod (called via `Invoke`) are marked as
        #       positional-only parameters, introduced in PEP570.
        #       See also `automation.IDispatch.Invoke`.
        #       See https://github.com/enthought/comtypes/issues/371
        for i, (_, argname, default) in enumerate(specs):
            if keyword.iskeyword(argname):
                inargs = ["*args: hints.Any", "**kwargs: hints.Any"]
                break
            if default is None:
                if has_optional:
                    # Required parameters are positioned after optional ones.
                    # This likely indicates a named propput or named propputref
                    # assignment in the form of `obj.prop[...] = ...`.
                    inargs.append("/")
                    # HACK: Something that goes into this conditional branch
                    #       should be a special callback.
                    inargs.append(_generate_trailing_params(specs[i:]))
                    break
                inargs.append(f"{argname}: hints.Incomplete")
            else:
                inargs.append(f"{argname}: hints.Incomplete = ...")
                has_optional = True
        else:
            # TODO: After named parameters are supported, the positional-only
            #       parameter markers will be removed.
            if inargs:
                inargs.append("/")
        out = _to_outtype(self.method.returns)
        in_ = ("self, " + ", ".join(inargs)) if inargs else "self"
        if self.method.doc is not None and not self.is_put_or_putref():
            content = f"def {name}({in_}) -> {out}: {_to_docstr(self.method.doc)}; ..."
        else:
            content = f"def {name}({in_}) -> {out}: ..."
        if keyword.iskeyword(name):
            content = f"pass  # avoid using a keyword for {content}"
        return content


class DispMethodsAnnotator(_MethodsAnnotator[typedesc.DispMethod]):
    def to_method_annotator(self, m: typedesc.DispMethod) -> DispMethodAnnotator:
        return DispMethodAnnotator(m)


class DispInterfaceMembersAnnotator:
    def __init__(self, itf: typedesc.DispInterface):
        self.itf = itf

    def _categorize_members(
        self,
    ) -> tuple[Iterable[typedesc.DispProperty], Iterable[typedesc.DispMethod]]:
        props: list[typedesc.DispProperty] = []
        methods: list[typedesc.DispMethod] = []
        for mem in self.itf.members:
            if isinstance(mem, typedesc.DispMethod):
                methods.append(mem)
            elif isinstance(mem, typedesc.DispProperty):
                props.append(mem)
        return props, methods

    def generate(self) -> str:
        props, methods = self._categorize_members()
        property_lines: list[str] = []
        for mem in props:
            out = _to_outtype(mem.typ)
            decorator = "@property  # dispprop"
            if mem.doc is not None:
                content = f"def {mem.name}(self) -> {out}: {_to_docstr(mem.doc)}; ..."
            else:
                content = f"def {mem.name}(self) -> {out}: ..."
            if keyword.iskeyword(mem.name):
                decorator = f"pass  # {decorator}"
                content = f"pass  # avoid using a keyword for {content}"
            property_lines.append(decorator)
            property_lines.append(content)
        dispprops = "\n".join(f"        {p}" for p in property_lines)
        dispmethods = DispMethodsAnnotator().generate(methods)
        return "\n".join(d for d in (dispprops, dispmethods) if d)


class FieldAnnotator:
    """Generates type annotations for structure/union fields.

    The annotations follow the pattern used in find_memleak.py:
    - For integer-like fields (c_int, c_long, DWORD, etc.), use CField[_CIntLikeT, int, _CIntLikeT | int]
    - For pointer fields to COM interfaces, use CField[_Pointer['IUnknown'], 'IUnknown', 'IUnknown']
    - For other pointer fields, use CField[_Pointer[...], ..., ...]
    - For floating point fields, use CField[c_float, float, c_float | float] etc.
    - For other fields, use hints.CField with appropriate type parameters
    """

    # Types that are _SimpleCData[int] (integer-like)
    # Note: char_type and wchar_t_type are NOT included here because they map to
    # c_char and c_wchar which are handled as special cases (bytes/str).
    _INTEGER_TYPES = {
        tlbparser.schar_type,
        tlbparser.uchar_type,
        tlbparser.short_type,
        tlbparser.ushort_type,
        tlbparser.int_type,
        tlbparser.uint_type,
        tlbparser.long_type,
        tlbparser.ulong_type,
        tlbparser.longlong_type,
        tlbparser.ulonglong_type,
    }

    # Types that are _SimpleCData[float] (floating point)
    _FLOAT_TYPES = {
        tlbparser.float_type,
        tlbparser.double_type,
    }

    def __init__(self, struct: typedesc.Structure | typedesc.Union) -> None:
        self.struct = struct
        self._namer = TypeNamer()

    def _get_field_type_annotation(self, field: typedesc.Field) -> str:
        """Generate a type annotation for a single field."""
        typ = field.typ
        # Get the real type (unwrap typedefs)
        real_typ = get_real_type(typ)

        # Get the type name and the CField type parameters
        type_name, get_type, set_type = self._to_field_type_params(real_typ)
        return f"hints.CField[{type_name}, {get_type}, {set_type}]"

    def _to_field_type_params(self, typ: Any) -> tuple[str, str, str]:
        """Convert a type description to CField type parameters.

        Returns a tuple of (type_name, get_type, set_type) for CField[type_name, get_type, set_type].
        """
        if isinstance(typ, typedesc.PointerType):
            # For pointers, get the pointee type
            pointee_type, pointee_get, pointee_set = self._to_field_type_params(typ.typ)
            type_name = f"hints.PTR[{pointee_type}]"
            # For COM interface pointers, the get/set type is the interface name
            if isinstance(typ.typ, (typedesc.ComInterface, typedesc.DispInterface)):
                return type_name, f"'{typ.typ.name}'", f"'{typ.typ.name}'"
            # For void pointers, use Incomplete for all types
            if typ.typ is tlbparser.void_type:
                return "hints.Incomplete", "hints.Incomplete", "hints.Incomplete"
            # For other pointers, use the pointee type for get/set
            return type_name, pointee_get, pointee_set
        elif isinstance(typ, typedesc.DispInterface):
            return f"'{typ.name}'", f"'{typ.name}'", f"'{typ.name}'"
        elif isinstance(typ, typedesc.ComInterface):
            return f"'{typ.name}'", f"'{typ.name}'", f"'{typ.name}'"
        elif isinstance(typ, typedesc.CoClass):
            impl, _ = typedesc.groupby_impltypeflags(typ.interfaces)
            if impl:
                meta = f"hints.FirstComItfOf['{typ.name}']"
                impl_type, impl_get, impl_set = self._to_field_type_params(impl[0])
                return f"hints.Annotated[{impl_type}, {meta}]", impl_get, impl_set
        elif isinstance(typ, typedesc.ArrayType):
            # For arrays, use the element type
            elem_type, elem_get, elem_set = self._to_field_type_params(typ.typ)
            type_name = f"hints.CArrayType[{elem_type}]"
            # For C arrays, the get/set type is Sequence of the element's get/set type
            # For nested arrays, this creates nested Sequences (e.g., Sequence[Sequence[int]])
            return type_name, f"Sequence[{elem_get}]", f"Sequence[{elem_set}]"
        elif isinstance(typ, typedesc.SAFEARRAYType):
            elem_type, elem_get, elem_set = self._to_field_type_params(typ.typ)
            type_name = f"hints.LP_SAFEARRAY[{elem_type}]"
            return type_name, f"Sequence[{elem_get}]", f"Sequence[{elem_set}]"
        elif isinstance(typ, typedesc.FundamentalType):
            # For fundamental types, use the type namer
            type_name = self._namer(typ)

            # Determine get/set types based on the fundamental type
            if typ in self._INTEGER_TYPES:
                return type_name, "int", f"{type_name} | int"
            elif typ in self._FLOAT_TYPES:
                return type_name, "float", f"{type_name} | float"
            elif typ is tlbparser.char_type:
                return type_name, "bytes", f"{type_name} | bytes"
            elif typ is tlbparser.wchar_t_type:
                return type_name, "str", f"{type_name} | str"
            elif typ is tlbparser.void_type:
                return type_name, "int", f"{type_name} | int"
            else:
                return type_name, "hints.Incomplete", "hints.Incomplete"
        elif isinstance(typ, typedesc.Typedef):
            # For typedefs, unwrap and recurse
            return self._to_field_type_params(typ.typ)
        elif isinstance(typ, (typedesc.Structure, typedesc.Union)):
            # For nested structures/unions, use the type name
            type_name = self._namer(typ)
            return type_name, type_name, type_name
        elif isinstance(typ, typedesc.Enumeration):
            type_name = self._namer(typ)
            return type_name, "int", f"{type_name} | int"
        # Fallback
        type_name = self._namer(typ)
        return type_name, "hints.Incomplete", "hints.Incomplete"

    def generate(self) -> str:
        """Generate field annotations for the structure/union."""
        if not self.struct.members:
            return ""

        lines: list[str] = []
        lines.append("    if TYPE_CHECKING:  # fields")
        for field in self.struct.members:
            if not isinstance(field, typedesc.Field):
                continue
            field_name = field.name
            annotation = self._get_field_type_annotation(field)
            content = f"        {field_name}: {annotation}"
            if keyword.iskeyword(field_name):
                content = f"        # avoid using a keyword; {field_name}: {annotation}"
            lines.append(content)
        return "\n".join(lines)
