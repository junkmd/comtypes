import types
import unittest
import warnings

from comtypes import automation, typeinfo
from comtypes.tools import tlbparser, typedesc


class _FakeLibAttr:
    def __init__(self, guid, syskind=typeinfo.SYS_WIN64):
        self.guid = guid
        self.lcid = 0
        self.syskind = syskind
        self.wMajorVerNum = 1
        self.wMinorVerNum = 0
        self.wLibFlags = 0

    def __repr__(self):
        # Mirror TLIBATTR.__repr__, which does not include syskind.
        return (
            f"TLIBATTR(GUID={self.guid}, "
            f"Version={self.wMajorVerNum}.{self.wMinorVerNum}, "
            f"LCID={self.lcid}, FLags=0x{self.wLibFlags:x})"
        )


class _FakeTypeLib:
    def __init__(self, name, guid, syskind=typeinfo.SYS_WIN64):
        self._name = name
        self._attr = _FakeLibAttr(guid, syskind)
        self.typeinfos = []

    def add(self, tinfo):
        tinfo.tlib = self
        tinfo.index = len(self.typeinfos)
        self.typeinfos.append(tinfo)
        return tinfo

    def GetLibAttr(self):
        return self._attr

    def GetDocumentation(self, index):
        assert index == -1
        return (self._name, None, 0, None)

    def GetTypeInfoCount(self):
        return len(self.typeinfos)

    def GetTypeInfo(self, index):
        return self.typeinfos[index]


class _FakeTypeInfo:
    def __init__(self, name, typekind, **typeattr):
        self._name = name
        self.tlib = None
        self.index = -1
        defaults = {
            "guid": "{11111111-1111-1111-1111-111111111111}",
            "lcid": 0,
            "wTypeFlags": 0,
            "cFuncs": 0,
            "cVars": 0,
            "cImplTypes": 0,
            "cbSizeInstance": 4,
            "cbAlignment": 4,
        }
        defaults.update(typeattr)
        self._typeattr = types.SimpleNamespace(typekind=typekind, **defaults)
        self.vars = []
        self.ref_typeinfos = {}
        self.impl_type_refs = {}

    def GetDocumentation(self, memid):
        if memid == -1:
            return (self._name, None, 0, None)
        return (self.vars[memid][0], None, 0, None)

    def GetContainingTypeLib(self):
        return (self.tlib, self.index)

    def GetTypeAttr(self):
        return self._typeattr

    def GetVarDesc(self, index):
        name, value = self.vars[index]
        return types.SimpleNamespace(
            memid=index,
            varkind=typeinfo.VAR_CONST,
            elemdescVar=types.SimpleNamespace(
                tdesc=types.SimpleNamespace(vt=automation.VT_I4)
            ),
            **{
                "_": types.SimpleNamespace(
                    lpvarValue=[types.SimpleNamespace(value=value)]
                )
            },
        )

    def GetRefTypeOfImplType(self, index):
        return self.impl_type_refs[index]

    def GetRefTypeInfo(self, href):
        return self.ref_typeinfos[href]


def _enum(name):
    return _FakeTypeInfo(name, typeinfo.TKIND_ENUM)


def _module(name, constants):
    tinfo = _FakeTypeInfo(name, typeinfo.TKIND_MODULE, cVars=len(constants))
    tinfo.vars = list(constants.items())
    return tinfo


class Test_IdentityCache(unittest.TestCase):
    def setUp(self):
        self.tlib = _FakeTypeLib("LocalLib", "{AAAAAAAA-0000-0000-0000-000000000001}")
        self.parser = tlbparser.TypeLibParser(self.tlib)

    def test_same_typeinfo_returns_same_object(self):
        enum = self.tlib.add(_enum("Foo"))
        first = self.parser.parse_typeinfo(enum)
        second = self.parser.parse_typeinfo(enum)
        self.assertIs(first, second)

    def test_external_same_name_is_not_local_description(self):
        local = self.parser.parse_typeinfo(self.tlib.add(_enum("Foo")))
        other_lib = _FakeTypeLib("OtherLib", "{BBBBBBBB-0000-0000-0000-000000000002}")
        external = self.parser.parse_typeinfo(other_lib.add(_enum("Foo")))
        self.assertIsInstance(external, typedesc.External)
        self.assertIsNot(external, local)
        # Both descriptions are in the generation list, under their
        # own typelib-qualified names.
        self.assertIn(local, self.parser.items.values())
        self.assertIn(external, self.parser.items.values())

    def test_external_same_name_is_not_local_constant(self):
        self.parser.parse_typeinfo(self.tlib.add(_module("Mod", {"Foo": 1})))
        other_lib = _FakeTypeLib("OtherLib", "{BBBBBBBB-0000-0000-0000-000000000002}")
        external = self.parser.parse_typeinfo(other_lib.add(_enum("Foo")))
        self.assertIsInstance(external, typedesc.External)

    def test_module_reparse_does_not_raise(self):
        module = self.tlib.add(_module("Mod", {"Foo": 1}))
        self.assertIsNone(self.parser.parse_typeinfo(module))
        self.assertIsNone(self.parser.parse_typeinfo(module))
        constants = [
            item
            for item in self.parser.items.values()
            if isinstance(item, typedesc.Constant)
        ]
        self.assertEqual(len(constants), 1)
        self.assertEqual(constants[0].module_name, "Mod")

    def test_type_and_constant_same_name_still_raises(self):
        # Fail-fast is preserved at this stage: the name collision is
        # not yet resolved, so generation must not silently proceed.
        self.parser.parse_typeinfo(self.tlib.add(_module("Mod", {"Foo": 1})))
        with self.assertRaises(ValueError):
            self.parser.parse_typeinfo(self.tlib.add(_enum("Foo")))

    def test_constant_and_type_same_name_still_raises(self):
        self.parser.parse_typeinfo(self.tlib.add(_enum("Foo")))
        with self.assertRaises(ValueError):
            self.parser.parse_typeinfo(self.tlib.add(_module("Mod", {"Foo": 1})))

    def test_ignored_interface_is_not_reparsed(self):
        baseless = self.tlib.add(
            _FakeTypeInfo("IBaseless", typeinfo.TKIND_INTERFACE, cImplTypes=0)
        )
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            self.assertIsNone(self.parser.parse_typeinfo(baseless))
            self.assertIsNone(self.parser.parse_typeinfo(baseless))
        self.assertEqual(len(caught), 1)
        self.assertNotIn(baseless, [type(item) for item in self.parser.items.values()])

    def test_dual_dispinterface_resolves_to_custom_portion(self):
        iunknown = self.tlib.add(
            _FakeTypeInfo(
                "IUnknown",
                typeinfo.TKIND_INTERFACE,
                cImplTypes=0,
                guid="{00000000-0000-0000-C000-000000000046}",
            )
        )
        custom = _FakeTypeInfo(
            "IFoo",
            typeinfo.TKIND_INTERFACE,
            cImplTypes=1,
            guid="{22222222-2222-2222-2222-222222222222}",
        )
        custom.impl_type_refs = {0: 0}
        custom.ref_typeinfos = {0: iunknown}
        self.tlib.add(custom)
        disp = _FakeTypeInfo(
            "IFoo",
            typeinfo.TKIND_DISPATCH,
            cImplTypes=1,
            guid="{22222222-2222-2222-2222-222222222222}",
        )
        disp.impl_type_refs = {-1: 0}
        disp.ref_typeinfos = {0: custom}
        self.tlib.add(disp)

        first = self.parser.parse_typeinfo(disp)
        self.assertIsInstance(first, typedesc.ComInterface)
        # Neither the dispinterface side nor the custom portion is
        # parsed again, and both resolve to the same description.
        self.assertIs(self.parser.parse_typeinfo(disp), first)
        self.assertIs(self.parser.parse_typeinfo(custom), first)


if __name__ == "__main__":
    unittest.main()
