import unittest as ut
from ctypes import POINTER, byref, c_bool, c_ubyte

import comtypes
import comtypes.client
from comtypes.lockbytes import ILockBytes
from comtypes.storage.flags import (
    LOCK_EXCLUSIVE,
    LOCK_ONLYONCE,
    LOCK_WRITE,
    STGTY_LOCKBYTES,
)


def _create_lockbytes() -> ILockBytes:
    lb = POINTER(ILockBytes)()  # type: ignore
    comtypes._ole32.CreateILockBytesOnHGlobal(None, c_bool(True), byref(lb))
    return lb  # type: ignore


class TestILockBytes(ut.TestCase):
    def setUp(self):
        self.lb = _create_lockbytes()
        self.initial_data = b"Some initial data"
        pv = (c_ubyte * len(self.initial_data)).from_buffer(
            bytearray(self.initial_data)
        )
        self.lb.RemoteWriteAt(0, pv, len(self.initial_data))
        self.lb.Flush()

    def test_remote_write_at(self):
        new_data = b"New data to write"
        pv = (c_ubyte * len(new_data)).from_buffer(bytearray(new_data))
        written = self.lb.RemoteWriteAt(0, pv, len(new_data))
        self.assertEqual(written, len(new_data))

        # Verify by reading
        read_buffer = (c_ubyte * len(new_data))()
        data_read = self.lb.RemoteReadAt(0, read_buffer, len(new_data))
        self.assertEqual(data_read, len(new_data))
        self.assertEqual(bytearray(read_buffer)[0:data_read], new_data)

    def test_flush(self):
        # Flushは戻り値がないため、呼び出しでエラーが発生しないことを確認
        try:
            self.lb.Flush()
        except Exception as e:
            self.fail(f"Flush raised an exception: {e}")

    def test_remote_read_at(self):
        # Test initial data read
        read_buffer = (c_ubyte * len(self.initial_data))()
        data_read = self.lb.RemoteReadAt(0, read_buffer, len(self.initial_data))
        self.assertEqual(data_read, len(self.initial_data))
        self.assertEqual(bytearray(read_buffer)[0:data_read], self.initial_data)

        # Test reading beyond current size (should return less data)
        read_buffer_large = (c_ubyte * (len(self.initial_data) + 10))()
        data_read_large = self.lb.RemoteReadAt(
            0, read_buffer_large, len(self.initial_data) + 10
        )
        self.assertEqual(data_read_large, len(self.initial_data))
        self.assertEqual(
            bytearray(read_buffer_large)[0:data_read_large], self.initial_data
        )

        # Test reading from an offset
        offset = 5
        expected_data = self.initial_data[offset:]
        read_buffer_offset = (c_ubyte * len(expected_data))()
        data_read_offset = self.lb.RemoteReadAt(
            offset, read_buffer_offset, len(expected_data)
        )
        self.assertEqual(data_read_offset, len(expected_data))
        self.assertEqual(
            bytearray(read_buffer_offset)[0:data_read_offset], expected_data
        )

    def test_set_size(self):
        # Set size to a smaller value
        new_size = 5
        self.lb.SetSize(new_size)

        statstg = self.lb.Stat(0)
        self.assertEqual(statstg.cbSize, new_size)

        # Verify data is truncated
        read_buffer = (c_ubyte * new_size)()
        data_read = self.lb.RemoteReadAt(0, read_buffer, new_size)
        self.assertEqual(data_read, new_size)
        self.assertEqual(
            bytearray(read_buffer)[0:data_read], self.initial_data[0:new_size]
        )

        # Set size to a larger value
        larger_size = len(self.initial_data) + 10
        self.lb.SetSize(larger_size)
        statstg_large = self.lb.Stat(0)
        self.assertEqual(statstg_large.cbSize, larger_size)

        # Verify existing data is still there, and new part is zero-filled (or undefined)
        # The first `new_size` bytes should be the truncated data
        read_buffer_large = (c_ubyte * new_size)()
        data_read_large = self.lb.RemoteReadAt(0, read_buffer_large, new_size)
        self.assertEqual(data_read_large, new_size)
        self.assertEqual(
            bytearray(read_buffer_large)[0:data_read_large],
            self.initial_data[0:new_size],
        )

        # Read beyond the original data, the content is undefined but should not crash
        read_buffer_beyond = (c_ubyte * (larger_size - new_size))()
        data_read_beyond = self.lb.RemoteReadAt(
            new_size, read_buffer_beyond, larger_size - new_size
        )
        # It should read some data up to the new size, potentially zero-filled
        self.assertEqual(data_read_beyond, (larger_size - new_size))

    def test_stat_cb_size(self):
        # Initial size check
        statstg = self.lb.Stat(0)
        self.assertEqual(statstg.cbSize, len(self.initial_data))

        # After writing more data
        additional_data = b" more data"
        pv = (c_ubyte * len(additional_data)).from_buffer(bytearray(additional_data))
        self.lb.RemoteWriteAt(len(self.initial_data), pv, len(additional_data))
        statstg_after_write = self.lb.Stat(0)
        self.assertEqual(
            statstg_after_write.cbSize, len(self.initial_data) + len(additional_data)
        )

    def test_stat_fields(self):
        statstg = self.lb.Stat(0)
        self.assertEqual(statstg.type, STGTY_LOCKBYTES)
        # grfMode for CreateILockBytesOnHGlobal does not allow setting, so it's 0 by default.
        self.assertEqual(statstg.grfMode, 0)
        # LockBytes supports LOCK_WRITE, LOCK_EXCLUSIVE, LOCK_ONLYONCE
        # However, for ILockBytes created with CreateILockBytesOnHGlobal, grfLocksSupported is 0.
        self.assertEqual(statstg.grfLocksSupported, 0)
        self.assertEqual(statstg.pwcsName, None)  # In-memory lockbytes has no name
        # clsid is typically CLSID_NULL for simple LockBytes
        self.assertEqual(
            statstg.clsid, comtypes.GUID("{00000000-0000-0000-0000-000000000000}")
        )

    def test_lock_unlock_region_exclusive(self):
        libOffset = 0
        cb = 5
        dwLockType = LOCK_EXCLUSIVE

        self.lb.LockRegion(libOffset, cb, dwLockType)

        # Lock中に他のプロセスからのアクセスは失敗するはずだが、
        # ここでは同一プロセス内なので成功することを期待
        write_data = b"abcde"
        pv_write = (c_ubyte * len(write_data)).from_buffer(bytearray(write_data))
        written = self.lb.RemoteWriteAt(libOffset, pv_write, len(write_data))
        self.assertEqual(written, len(write_data))

        self.lb.UnlockRegion(libOffset, cb, dwLockType)

        # ロック解除後に読み込みを試みる
        read_buffer = (c_ubyte * len(write_data))()
        data_read = self.lb.RemoteReadAt(libOffset, read_buffer, len(write_data))
        self.assertEqual(data_read, len(write_data))
        self.assertEqual(bytearray(read_buffer)[0:data_read], write_data)

    def test_lock_unlock_region_write(self):
        libOffset = 0
        cb = 5
        dwLockType = LOCK_WRITE

        self.lb.LockRegion(libOffset, cb, dwLockType)

        # LOCK_WRITE中に書き込みを試みる
        write_data = b"fghij"
        pv_write = (c_ubyte * len(write_data)).from_buffer(bytearray(write_data))
        written = self.lb.RemoteWriteAt(libOffset, pv_write, len(write_data))
        self.assertEqual(written, len(write_data))

        # LOCK_WRITE中に読み込みを試みる (成功するはず)
        read_buffer = (c_ubyte * len(write_data))()
        data_read = self.lb.RemoteReadAt(libOffset, read_buffer, len(write_data))
        self.assertEqual(data_read, len(write_data))
        self.assertEqual(bytearray(read_buffer)[0:data_read], write_data)

        self.lb.UnlockRegion(libOffset, cb, dwLockType)

    def test_lock_unlock_region_onlyonce(self):
        # LOCK_ONLYONCEは一度しかロックできないため、再ロックはエラーになるはず
        libOffset = 0
        cb = 5
        dwLockType = LOCK_ONLYONCE

        self.lb.LockRegion(libOffset, cb, dwLockType)

        # 2度目のロックがCOMErrorを発生させないことを確認（実装依存）
        try:
            self.lb.LockRegion(libOffset, cb, dwLockType)
        except comtypes.COMError:
            self.fail(
                "LockRegion with LOCK_ONLYONCE should not raise COMError on second lock for in-memory ILockBytes"
            )

        self.lb.UnlockRegion(libOffset, cb, dwLockType)
