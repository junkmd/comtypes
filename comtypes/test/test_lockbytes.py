import unittest as ut
from ctypes import POINTER, byref, c_bool, c_ubyte

import comtypes
import comtypes.client
from comtypes.lockbytes import ILockBytes


def _create_lockbytes() -> ILockBytes:
    lb = POINTER(ILockBytes)()  # type: ignore
    comtypes._ole32.CreateILockBytesOnHGlobal(None, c_bool(True), byref(lb))
    return lb  # type: ignore


class Test(ut.TestCase):
    def test(self):
        lb = _create_lockbytes()
        test_data = "Some data".encode("utf-8")
        pv = (c_ubyte * len(test_data)).from_buffer(bytearray(test_data))
        written = lb.RemoteWriteAt(0, pv, len(test_data))
        self.assertEqual(written, len(test_data))
        lb.Flush()
        read_buffer = (c_ubyte * 1024)()
        data_read = lb.RemoteReadAt(0, read_buffer, 1024)
        self.assertEqual(data_read, len(test_data))
        self.assertEqual(bytearray(read_buffer)[0:data_read], test_data)
        lb.SetSize(4)
        read_buffer = (c_ubyte * 1024)()
        data_read = lb.RemoteReadAt(0, read_buffer, 1024)
        self.assertEqual(data_read, 4)
        self.assertEqual(bytearray(read_buffer)[0:data_read], b"Some")
        statstg = lb.Stat(0)
        self.assertEqual(statstg.cbSize, 4)
