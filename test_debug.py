import ast
from comtypes.tools import tlbparser, typedesc
from comtypes.tools.codegenerator import typeannotator
from comtypes.tools.codegenerator.helpers import TypeNamer, get_real_type

# Recreate the test structure
iunknown_type = typedesc.ComInterface('IUnknown', '{00000000-0000-0000-C000-000000000046}', [], None, None)
idispatch_type = typedesc.ComInterface('IDispatch', '{00020400-0000-0000-C000-000000000046}', [], None, None)
enum = typedesc.Enumeration('TestEnum', tlbparser.int_type, [('A', 1), ('B', 2)])
inner_struct = typedesc.Structure('InnerStruct', align=8, size=32)
my_int = typedesc.Typedef('MyInt', tlbparser.int_type)
my_int_ptr = typedesc.Typedef('MyIntPtr', tlbparser.PTR(tlbparser.int_type))
my_struct = typedesc.Typedef('MyStruct', typedesc.Structure('Inner', align=8, size=32))
coclass = typedesc.CoClass('MyCoClass', '{00000000-0000-0000-0000-000000000001}', [], None, None)
coclass.add_interface(iunknown_type, 0)

struct = typedesc.Structure('TestSyntaxStruct', align=8, size=32)
struct.members = [
    typedesc.Field('tag', tlbparser.int_type),
    typedesc.Field('count', tlbparser.long_type),
    typedesc.Field('flags', tlbparser.ulong_type),
    typedesc.Field('value', tlbparser.longlong_type),
    typedesc.Field('ratio', tlbparser.float_type),
    typedesc.Field('precision', tlbparser.double_type),
    typedesc.Field('letter', tlbparser.char_type),
    typedesc.Field('wletter', tlbparser.wchar_t_type),
    typedesc.Field('unk', tlbparser.PTR(iunknown_type)),
    typedesc.Field('disp', tlbparser.PTR(idispatch_type)),
    typedesc.Field('int_ptr', tlbparser.PTR(tlbparser.int_type)),
    typedesc.Field('wchar_ptr', tlbparser.PTR(tlbparser.wchar_t_type)),
    typedesc.Field('inner', inner_struct),
    typedesc.Field('status', enum),
    typedesc.Field('class', tlbparser.int_type),
    typedesc.Field('def', tlbparser.long_type),
    typedesc.Field('for', tlbparser.short_type),
    typedesc.Field('data', tlbparser.PTR(tlbparser.void_type)),
    typedesc.Field('int_array', typedesc.ArrayType(tlbparser.int_type, 0, 9)),
    typedesc.Field('nested_array', typedesc.ArrayType(typedesc.ArrayType(tlbparser.short_type, 0, 1), 0, 2)),
    typedesc.Field('int_safearray', typedesc.SAFEARRAYType(tlbparser.int_type)),
    typedesc.Field('bstr_safearray', typedesc.SAFEARRAYType(tlbparser.BSTR_type)),
    typedesc.Field('my_int', my_int),
    typedesc.Field('my_int_ptr', my_int_ptr),
    typedesc.Field('my_struct', my_struct),
    typedesc.Field('coclass_field', coclass),
    typedesc.Field('com_itf', iunknown_type),
    typedesc.Field('disp_itf', idispatch_type),
]

result = typeannotator.FieldAnnotator(struct).generate()
print(result)