import contextlib
import ctypes
import unittest as ut
from ctypes import POINTER, c_ulong, c_void_p

import comtypes.client
from comtypes import CLSCTX_INPROC_SERVER, COMMETHOD, GUID, HRESULT, IUnknown


class IEnumUnknown(IUnknown):
    _iid_ = GUID("{00000100-0000-0000-C000-000000000046}")


IEnumUnknown._methods_ = [
    COMMETHOD(
        [],
        HRESULT,
        "Next",
        (["in"], c_ulong, "celt"),
        (["in"], POINTER(POINTER(IUnknown)), "rgelt"),
        (["out"], POINTER(c_ulong), "pceltFetched"),
    ),
    COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong, "celt")),
    COMMETHOD([], HRESULT, "Reset"),
    COMMETHOD(
        [], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumUnknown)), "ppenum")
    ),
]


def create_enum_unknown() -> IEnumUnknown:
    # The double lives in the in-process test server
    # (source/CppTestSrvInproc); see its README for registration.
    return comtypes.client.CreateObject(
        "Comtypes.EnumUnknownTest",
        clsctx=CLSCTX_INPROC_SERVER,
        interface=IEnumUnknown,
    )


def fetched_identities(items, fetched):
    return [ctypes.cast(items[index], c_void_p).value for index in range(fetched)]


class Test_IEnum(ut.TestCase):
    def test_ienum(self):
        with contextlib.redirect_stdout(None):  # suppress warnings, see test_client.py
            comtypes.client.GetModule("msvidctl.dll")
        from comtypes.gen import MSVidCtlLib as vidlib

        CLSID_AviSplitter = GUID("{1b544c20-fd0b-11ce-8c63-00aa0044b51e}")

        avisplitter = comtypes.client.CreateObject(
            CLSID_AviSplitter,
            interface=vidlib.IBaseFilter,
        )
        pinEnum = avisplitter.EnumPins()
        self.assertIsInstance(pinEnum, POINTER(vidlib.IEnumPins))
        # make sure pinEnum is iterable and non-empty
        pins = list(pinEnum)
        self.assertGreater(len(pins), 0)


class Test_IEnumUnknown(ut.TestCase):
    # The double enumerates two distinct element objects; the tests
    # distinguish them by COM identity and pin the standard
    # enumeration semantics of Next, Skip, Reset, and Clone.
    def setUp(self):
        try:
            self.enum = create_enum_unknown()
        except OSError:
            self.skipTest("This depends on the in-process COM test server.")
        items = (POINTER(IUnknown) * 2)()
        fetched = self.enum.Next(2, ctypes.cast(items, POINTER(POINTER(IUnknown))))
        self.assertEqual(fetched, 2)
        self.identities = fetched_identities(items, fetched)
        self.assertNotEqual(self.identities[0], self.identities[1])
        self.enum.Reset()

    def test_next_one_by_one(self):
        for expected in self.identities:
            items = (POINTER(IUnknown) * 1)()
            fetched = self.enum.Next(1, ctypes.cast(items, POINTER(POINTER(IUnknown))))
            self.assertEqual(fetched, 1)
            self.assertEqual(fetched_identities(items, fetched), [expected])
        items = (POINTER(IUnknown) * 1)()
        fetched = self.enum.Next(1, ctypes.cast(items, POINTER(POINTER(IUnknown))))
        self.assertEqual(fetched, 0)

    def test_next_partial_and_reset(self):
        items = (POINTER(IUnknown) * 3)()
        fetched = self.enum.Next(3, ctypes.cast(items, POINTER(POINTER(IUnknown))))
        self.assertEqual(fetched, 2)
        self.assertEqual(fetched_identities(items, fetched), self.identities)
        self.enum.Reset()
        items = (POINTER(IUnknown) * 2)()
        fetched = self.enum.Next(2, ctypes.cast(items, POINTER(POINTER(IUnknown))))
        self.assertEqual(fetched, 2)
        self.assertEqual(fetched_identities(items, fetched), self.identities)

    def test_skip(self):
        # (skip count, expected HRESULT, identity fetched afterwards)
        cases = [
            (1, 0, self.identities[1]),
            (2, 0, None),
            (3, 1, None),  # S_FALSE: fewer than requested remain
        ]
        for count, expected_hr, expected_identity in cases:
            with self.subTest(count=count):
                self.enum.Reset()
                self.assertEqual(self.enum.Skip(count), expected_hr)
                items = (POINTER(IUnknown) * 1)()
                fetched = self.enum.Next(
                    1, ctypes.cast(items, POINTER(POINTER(IUnknown)))
                )
                if expected_identity is None:
                    self.assertEqual(fetched, 0)
                else:
                    self.assertEqual(
                        fetched_identities(items, fetched), [expected_identity]
                    )

    def test_clone(self):
        items = (POINTER(IUnknown) * 1)()
        fetched = self.enum.Next(1, ctypes.cast(items, POINTER(POINTER(IUnknown))))
        self.assertEqual(fetched_identities(items, fetched), [self.identities[0]])
        clone = self.enum.Clone()
        # The clone starts at the same position and then advances
        # independently of the original.
        for enumerator in (clone, self.enum):
            items = (POINTER(IUnknown) * 1)()
            fetched = enumerator.Next(1, ctypes.cast(items, POINTER(POINTER(IUnknown))))
            self.assertEqual(fetched_identities(items, fetched), [self.identities[1]])
        items = (POINTER(IUnknown) * 1)()
        fetched = clone.Next(1, ctypes.cast(items, POINTER(POINTER(IUnknown))))
        self.assertEqual(fetched, 0)


if __name__ == "__main__":
    ut.main()
