import unittest
from ctypes import POINTER, c_int, c_longlong, c_ulong, c_ulonglong, c_ushort, c_wchar_p
from enum import IntFlag
from typing import TYPE_CHECKING, Tuple

import comtypes.client
from comtypes import COMMETHOD, GUID, HRESULT, IUnknown
from comtypes.automation import VARIANT
from comtypes.monikers import IEnumMoniker, IMoniker
from comtypes.persist import IPersist, IPropertyBag

if TYPE_CHECKING:
    from comtypes import hints  # noqa  # type: ignore

comtypes.client.GetModule("quartz.dll")
from comtypes.gen.QuartzTypeLib import IAMCollection, IMediaControl

WSTRING = c_wchar_p


class tagCameraControlFlags(IntFlag):
    CameraControl_Flags_Auto = 1
    CameraControl_Flags_Manual = 2


class tagCameraControlProperty(IntFlag):
    CameraControl_Pan = 0
    CameraControl_Tilt = 1
    CameraControl_Roll = 2
    CameraControl_Zoom = 3
    CameraControl_Exposure = 4
    CameraControl_Iris = 5
    CameraControl_Focus = 6


PIN_CATEGORY_CAPTURE = GUID("{fb6c4281-0353-11d1-905f-0000c0cc16ba}")
PIN_CATEGORY_PREVIEW = GUID("{fb6c4282-0353-11d1-905f-0000c0cc16ba}")

MEDIATYPE_Interleaved = GUID("{73766169-0000-0010-8000-00aa00389b71}")
MEDIATYPE_Video = GUID("{73646976-0000-0010-8000-00AA00389B71}")

CLSID_CaptureGraphBuilder2 = GUID("{BF87B6E1-8C27-11D0-B3F0-00AA003761C5}")
CLSID_FilterGraph = GUID("{E436EBB3-524F-11CE-9F53-0020AF0BA770}")
CLSID_VideoInputDeviceCategory = GUID("{860BB310-5D01-11d0-BD3B-00A0C911CE86}")
CLSID_SystemDeviceEnum = GUID("{62BE5D10-60EB-11d0-BD3B-00A0C911CE86}")

CDEF_DEVMON_CMGR_DEVICE = 0x0010
CDEF_DEVMON_DMO = 0x0020
CDEF_DEVMON_PNP_DEVICE = 0x0040
CDEF_DEVMON_FILTER = 0x0080
CDEF_DEVMON_SELECTIVE_MASK = 0x00F0


class ICreateDevEnum(IUnknown):
    _case_insensitive_ = True
    _iid_ = GUID("{29840822-5B84-11D0-BD3B-00A0C911CE86}")
    _idlflags_ = []

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "CreateClassEnumerator",
            (["in"], POINTER(GUID), "clsidDeviceClass"),
            (["out"], POINTER(POINTER(IEnumMoniker)), "ppenumMoniker"),
            (["in"], c_ulong, "dwFlags"),
        ),
    ]

    if TYPE_CHECKING:  # commembers

        def CreateClassEnumerator(
            self, clsidDeviceClass: GUID, dwFlags: int
        ) -> IEnumMoniker: ...


# interfaces haven't been defined yet, but they work in this test.
IGraphBuilder = IUnknown
IFileSinkFilter = IUnknown
IPin = IUnknown
IAMCopyCaptureFileProgress = IUnknown
IFilterGraph = IUnknown


class IMediaFilter(IPersist):
    _case_insensitive_ = True
    _iid_ = GUID("{56A86899-0AD4-11CE-B03A-0020AF0BA770}")
    _idlflags_ = []
    _methods_ = []  # undefined, but this interface works in this test.


class IBaseFilter(IMediaFilter):
    _case_insensitive_ = True
    _iid_ = GUID("{56A86895-0AD4-11CE-B03A-0020AF0BA770}")
    _idlflags_ = []
    _methods_ = []  # undefined, but this interface works in this test.


# values for enumeration '_PinDirection'
PINDIR_INPUT = 0
PINDIR_OUTPUT = 1
_PinDirection = c_int  # enum


class ICaptureGraphBuilder2(IUnknown):
    _case_insensitive_ = True
    _iid_ = GUID("{93E5A4E0-2D50-11D2-ABFA-00A0C9C6E38D}")
    _idlflags_ = []

    _methods_ = [
        COMMETHOD(
            [], HRESULT, "SetFiltergraph", (["in"], POINTER(IGraphBuilder), "pfg")
        ),
        COMMETHOD(
            [],
            HRESULT,
            "GetFiltergraph",
            (["out", "retval"], POINTER(POINTER(IGraphBuilder)), "ppfg"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "SetOutputFileName",
            (["in"], POINTER(GUID), "pType"),
            (["in"], WSTRING, "lpstrFile"),
            (["out"], POINTER(POINTER(IBaseFilter)), "ppf"),
            (["out"], POINTER(POINTER(IFileSinkFilter)), "ppSink"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "RemoteFindInterface",
            (["in"], POINTER(GUID), "pCategory"),
            (["in"], POINTER(GUID), "pType"),
            (["in"], POINTER(IBaseFilter), "pf"),
            (["in"], POINTER(GUID), "riid"),
            (["out"], POINTER(POINTER(IUnknown)), "ppint"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "RenderStream",
            (["in"], POINTER(GUID), "pCategory"),
            (["in"], POINTER(GUID), "pType"),
            (["in"], POINTER(IUnknown), "pSource"),
            (["in"], POINTER(IBaseFilter), "pfCompressor"),
            (["in"], POINTER(IBaseFilter), "pfRenderer"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "ControlStream",
            (["in"], POINTER(GUID), "pCategory"),
            (["in"], POINTER(GUID), "pType"),
            (["in"], POINTER(IBaseFilter), "pFilter"),
            (["in"], POINTER(c_longlong), "pstart"),
            (["in"], POINTER(c_longlong), "pStop"),
            (["in"], c_ushort, "wStartCookie"),
            (["in"], c_ushort, "wStopCookie"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "AllocCapFile",
            (["in"], WSTRING, "lpstr"),
            (["in"], c_ulonglong, "dwlSize"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "CopyCaptureFile",
            (["in"], WSTRING, "lpwstrOld"),
            (["in"], WSTRING, "lpwstrNew"),
            (["in"], c_int, "fAllowEscAbort"),
            (["in"], POINTER(IAMCopyCaptureFileProgress), "pCallback"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "FindPin",
            (["in"], POINTER(IUnknown), "pSource"),
            (["in"], _PinDirection, "pindir"),
            (["in"], POINTER(GUID), "pCategory"),
            (["in"], POINTER(GUID), "pType"),
            (["in"], c_int, "fUnconnected"),
            (["in"], c_int, "num"),
            (["out"], POINTER(POINTER(IPin)), "ppPin"),
        ),
    ]

    if TYPE_CHECKING:  # commembers

        def SetFiltergraph(self, pfg: IGraphBuilder) -> hints.Hresult: ...
        def GetFiltergraph(self) -> IGraphBuilder: ...
        def SetOutputFileName(
            self, pType: GUID, lpstrFile: str
        ) -> Tuple[IBaseFilter, IFileSinkFilter]: ...
        def RemoteFindInterface(
            self, pCategory: GUID, pType: GUID, pf: IBaseFilter, riid: GUID
        ) -> IUnknown: ...
        def RenderStream(
            self,
            pCategory: GUID,
            pType: GUID,
            pSource: IUnknown,
            pfCompressor: IBaseFilter,
            pfRenderer: IBaseFilter,
        ) -> hints.Hresult: ...
        def ControlStream(
            self,
            pCategory: GUID,
            pType: GUID,
            pFilter: IBaseFilter,
            pstart: int,
            pStop: int,
            wStartCookie: int,
            wStopCookie: int,
        ) -> hints.Hresult: ...
        def AllocCapFile(self, lpstr: str, dwlSize: int) -> hints.Hresult: ...
        def CopyCaptureFile(
            self,
            lpwstrOld: str,
            lpwstrNew: str,
            fAllowEscAbort: int,
            pCallback: IAMCopyCaptureFileProgress,
        ) -> hints.Hresult: ...
        def FindPin(
            self,
            pSource: IUnknown,
            pindir: int,
            pCategory: GUID,
            pType: GUID,
            fUnconnected: int,
            num: int,
        ) -> IPin: ...


class IAMCameraControl(IUnknown):
    _case_insensitive_ = True
    _iid_ = GUID("{C6E13370-30AC-11D0-A18C-00A0C9118956}")
    _idlflags_ = []

    _methods_ = [
        COMMETHOD(
            [],
            HRESULT,
            "GetRange",
            (["in"], c_int, "Property"),
            (["out"], POINTER(c_int), "pMin"),
            (["out"], POINTER(c_int), "pMax"),
            (["out"], POINTER(c_int), "pSteppingDelta"),
            (["out"], POINTER(c_int), "pDefault"),
            (["out"], POINTER(c_int), "pCapsFlags"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "Set",
            (["in"], c_int, "Property"),
            (["in"], c_int, "lValue"),
            (["in"], c_int, "Flags"),
        ),
        COMMETHOD(
            [],
            HRESULT,
            "Get",
            (["in"], c_int, "Property"),
            (["out"], POINTER(c_int), "lValue"),
            (["out"], POINTER(c_int), "Flags"),
        ),
    ]

    if TYPE_CHECKING:  # commembers

        def GetRange(self, Property: int) -> Tuple[int, int, int, int, int]: ...
        def Set(self, Property: int, lValue: int, Flags: int) -> hints.Hresult: ...
        def Get(self, Property: int) -> Tuple[int, int]: ...


class Test(unittest.TestCase):
    def _create_dev_enum(self) -> ICreateDevEnum:
        return comtypes.client.CreateObject(
            CLSID_SystemDeviceEnum, interface=ICreateDevEnum
        )

    def _get_friendly_name(self, mon: IMoniker) -> str:
        pb = mon.QueryInterface(IPropertyBag)
        return pb.Read("FriendlyName", VARIANT(), None)

    def _bind_to_basefilter(self, mon: IMoniker) -> IBaseFilter:
        src = mon.RemoteBindToObject(None, None, IBaseFilter._iid_)
        return src.QueryInterface(IBaseFilter)

    def _create_filter_graph(self) -> IFilterGraph:
        return comtypes.client.CreateObject(CLSID_FilterGraph, interface=IFilterGraph)

    def _create_capture_graph_builder(self) -> ICaptureGraphBuilder2:
        return comtypes.client.CreateObject(
            CLSID_CaptureGraphBuilder2, interface=ICaptureGraphBuilder2
        )

    def _find_video_capture_camera_ctrl(
        self, cgb: ICaptureGraphBuilder2, src: IBaseFilter
    ) -> IAMCameraControl:
        cc = cgb.RemoteFindInterface(
            PIN_CATEGORY_CAPTURE, MEDIATYPE_Video, src, IAMCameraControl._iid_
        )
        return cc.QueryInterface(IAMCameraControl)

    def test(self):
        dev_enum = self._create_dev_enum()
        # https://learn.microsoft.com/en-us/windows/win32/api/strmif/nf-strmif-icreatedevenum-createclassenumerator
        # If flag is zero, the method enumerates every filter in the category.
        for mon in dev_enum.CreateClassEnumerator(CLSID_VideoInputDeviceCategory, 0):
            with self.subTest(name=self._get_friendly_name(mon)):
                src = self._bind_to_basefilter(mon)
                fg = self._create_filter_graph()
                mc = fg.QueryInterface(IMediaControl)
                self.assertIsInstance(mc.FilterCollection, IAMCollection)
                cgb = self._create_capture_graph_builder()
                cgb.SetFiltergraph(fg)
                cc = self._find_video_capture_camera_ctrl(cgb, src)
                pmin, pmax, stepd, pdef, capsf = cc.GetRange(
                    tagCameraControlProperty.CameraControl_Exposure
                )
                lval, flags = cc.Get(tagCameraControlProperty.CameraControl_Exposure)
                # cc.Set(
                #     tagCameraControlProperty.CameraControl_Exposure,
                #     lval,
                #     tagCameraControlFlags.CameraControl_Flags_Auto,
                # )
                self.assertTrue(pmin <= lval <= pmax)
            break  # A single camera is enough to test the COM features.
        else:
            # If no camera is detected, the test will be skipped.
            raise unittest.SkipTest("No camera")
