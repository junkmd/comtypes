import unittest as ut
from ctypes import Array, c_ubyte

from comtypes import GUID
from comtypes.lockbytes import STATFLAG_DEFAULT, STATFLAG_NONAME, ILockBytes
from comtypes.stream import LOCK_EXCLUSIVE, LOCK_ONLYONCE, LOCK_WRITE, STGTY_LOCKBYTES
from comtypes.test.lockbytes_helper import CreateILockBytesOnHGlobal


def _buffer(data: bytes) -> "Array[c_ubyte]":
    return (c_ubyte * len(data)).from_buffer(bytearray(data))


class TestILockBytes(ut.TestCase):
    def setUp(self):
        self.lb = CreateILockBytesOnHGlobal()
        self.data = b"Some initial data"
        written = self.lb.RemoteWriteAt(0, _buffer(self.data), len(self.data))
        self.assertEqual(written, len(self.data))
        self.lb.Flush()

    def test_iid(self):
        self.assertEqual(
            ILockBytes._iid_, GUID("{0000000A-0000-0000-C000-000000000046}")
        )
        # QueryInterface through the static definition succeeds.
        self.assertIsInstance(self.lb.QueryInterface(ILockBytes), ILockBytes)

    def test_write_read_roundtrip(self):
        new_data = b"New data to write"
        written = self.lb.RemoteWriteAt(0, _buffer(new_data), len(new_data))
        self.assertEqual(written, len(new_data))
        read_buffer = (c_ubyte * len(new_data))()
        read = self.lb.RemoteReadAt(0, read_buffer, len(new_data))
        self.assertEqual(read, len(new_data))
        self.assertEqual(bytes(read_buffer), new_data)

    def test_read_offset_and_beyond_end(self):
        offset = 5
        read_buffer = (c_ubyte * (len(self.data) - offset))()
        read = self.lb.RemoteReadAt(offset, read_buffer, len(read_buffer))
        self.assertEqual(read, len(self.data) - offset)
        self.assertEqual(bytes(read_buffer), self.data[offset:])
        # Reading past the end returns only the available bytes.
        large = (c_ubyte * (len(self.data) + 10))()
        read = self.lb.RemoteReadAt(0, large, len(large))
        self.assertEqual(read, len(self.data))
        self.assertEqual(bytes(large)[:read], self.data)

    def test_set_size(self):
        self.lb.SetSize(5)
        self.assertEqual(self.lb.Stat(STATFLAG_NONAME).cbSize, 5)
        read_buffer = (c_ubyte * 5)()
        self.assertEqual(self.lb.RemoteReadAt(0, read_buffer, 5), 5)
        self.assertEqual(bytes(read_buffer), self.data[:5])
        larger = len(self.data) + 10
        self.lb.SetSize(larger)
        self.assertEqual(self.lb.Stat(STATFLAG_NONAME).cbSize, larger)
        read_buffer = (c_ubyte * 5)()
        self.assertEqual(self.lb.RemoteReadAt(0, read_buffer, 5), 5)
        self.assertEqual(bytes(read_buffer), self.data[:5])

    def test_stat(self):
        stat = self.lb.Stat(STATFLAG_DEFAULT)
        self.assertEqual(stat.cbSize, len(self.data))
        self.assertEqual(stat.type, STGTY_LOCKBYTES)
        # In-memory lock bytes have no name; the static tagSTATSTG
        # contract has already freed any callee allocation.
        self.assertIsNone(stat.pwcsName)
        self.assertEqual(stat.grfMode, 0)
        self.assertEqual(stat.grfLocksSupported, 0)
        self.assertEqual(stat.clsid, GUID("{00000000-0000-0000-0000-000000000000}"))

    def test_lock_unlock_region(self):
        # The HGLOBAL implementation does not enforce locking
        # against the same process; this pins that each lock type
        # is accepted and can be unlocked again.
        for lock_type in (LOCK_WRITE, LOCK_EXCLUSIVE, LOCK_ONLYONCE):
            with self.subTest(lock_type=lock_type):
                self.lb.LockRegion(0, 5, lock_type)
                self.lb.UnlockRegion(0, 5, lock_type)


if __name__ == "__main__":
    ut.main()
