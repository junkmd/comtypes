"""Tests for comtypes.process_monitor module.

This module tests the ComServerProcessMonitor, ProcessInfo, TrackedComObject,
and related functionality for tracking out-of-proc COM server processes.
"""

import unittest
from unittest.mock import MagicMock, patch

from comtypes import GUID
from comtypes.process_monitor import (
    EXCEPTION_BREAKPOINT,
    EXCEPTION_WX86_BREAKPOINT,
    RPC_E_DISCONNECTED,
    RPC_S_SERVER_UNAVAILABLE,
    ComServerProcessMonitor,
    CreateObjectWithTracking,
    GetActiveObjectWithTracking,
    ProcessInfo,
    TrackedComObject,
    get_exception_name,
    get_global_monitor,
    set_global_monitor,
)


class TestProcessInfo(unittest.TestCase):
    """Tests for ProcessInfo dataclass."""

    def test_process_info_creation(self):
        """Test basic ProcessInfo creation and properties."""
        pid = 1234
        info = ProcessInfo(pid=pid, image_name="test.exe", command_line="test.exe /arg")

        self.assertEqual(info.pid, pid)
        self.assertEqual(info.image_name, "test.exe")
        self.assertEqual(info.command_line, "test.exe /arg")
        self.assertTrue(info.is_running)
        self.assertIsNone(info.end_time)
        self.assertIsNone(info.exit_code)

    def test_process_info_duration(self):
        """Test duration property."""
        info = ProcessInfo(pid=1234)
        # Duration should be positive (time since creation)
        self.assertGreater(info.duration, 0)

        # After setting end_time
        import datetime

        info.end_time = info.start_time + datetime.timedelta(seconds=5)
        self.assertAlmostEqual(info.duration, 5.0, places=1)

    def test_process_info_add_exception(self):
        """Test adding exception records."""
        info = ProcessInfo(pid=1234)
        exc = {"code": 0x80000003, "name": "STATUS_BREAKPOINT", "first_chance": True}
        info.add_exception(exc)
        self.assertEqual(len(info.exceptions), 1)
        self.assertEqual(info.exceptions[0]["code"], 0x80000003)

    def test_process_info_repr(self):
        """Test string representation."""
        info = ProcessInfo(pid=1234, image_name="server.exe")
        self.assertIn("1234", repr(info))
        self.assertIn("server.exe", repr(info))
        self.assertIn("running", repr(info))

        info.end_time = datetime.datetime.now()
        info.exit_code = 0
        self.assertIn("exited(0)", repr(info))


class TestExceptionNames(unittest.TestCase):
    """Tests for exception name mapping."""

    def test_known_exceptions(self):
        """Test known exception codes have names."""
        self.assertEqual(get_exception_name(EXCEPTION_BREAKPOINT), "STATUS_BREAKPOINT")
        self.assertEqual(
            get_exception_name(EXCEPTION_WX86_BREAKPOINT), "STATUS_WX86_BREAKPOINT"
        )
        self.assertEqual(get_exception_name(RPC_E_DISCONNECTED), "RPC_E_DISCONNECTED")
        self.assertEqual(
            get_exception_name(RPC_S_SERVER_UNAVAILABLE), "RPC_S_SERVER_UNAVAILABLE"
        )

    def test_unknown_exception(self):
        """Test unknown exception codes return hex format."""
        self.assertEqual(get_exception_name(0xDEADBEEF), "0xDEADBEEF")


class TestComServerProcessMonitor(unittest.TestCase):
    """Tests for ComServerProcessMonitor class."""

    def setUp(self):
        """Set up test monitor."""
        # Use a fresh monitor for each test
        self.monitor = ComServerProcessMonitor()

    def tearDown(self):
        """Clean up monitor."""
        self.monitor.stop_monitoring()

    def test_monitor_creation(self):
        """Test monitor can be created."""
        self.assertIsInstance(self.monitor, ComServerProcessMonitor)
        self.assertEqual(len(self.monitor.get_all_processes()), 0)

    def test_get_process_info_not_found(self):
        """Test getting info for non-existent PID returns None."""
        self.assertIsNone(self.monitor.get_process_info(99999))

    def test_get_all_processes_empty(self):
        """Test getting all processes when empty."""
        self.assertEqual(self.monitor.get_all_processes(), [])

    def test_context_manager(self):
        """Test monitor works as context manager."""
        with ComServerProcessMonitor() as monitor:
            self.assertIsInstance(monitor, ComServerProcessMonitor)
        # Should be cleaned up after exit

    def test_launch_server_invalid_command(self):
        """Test launching non-existent command fails."""
        with self.assertRaises(OSError):
            self.monitor.launch_server("nonexistent_command_xyz_123.exe")

    @unittest.skip("Requires actual server executable - integration test")
    def test_launch_server_real(self):
        """Test launching a real server process (integration test)."""
        # This would require a real COM server executable
        # Skipped in unit tests
        pass

    def test_attach_to_invalid_pid(self):
        """Test attaching to non-existent PID fails gracefully."""
        result = self.monitor.attach_to_process(999999)
        self.assertFalse(result)

    def test_detach_from_invalid_pid(self):
        """Test detaching from non-existent PID fails gracefully."""
        result = self.monitor.detach_from_process(999999)
        self.assertFalse(result)

    def test_wait_for_exit_invalid_pid(self):
        """Test waiting for non-existent PID returns None."""
        result = self.monitor.wait_for_exit(999999, timeout=0.1)
        self.assertIsNone(result)

    def test_terminate_invalid_pid(self):
        """Test terminating non-existent PID returns False."""
        result = self.monitor.terminate(999999)
        self.assertFalse(result)


class TestTrackedComObject(unittest.TestCase):
    """Tests for TrackedComObject wrapper."""

    def setUp(self):
        """Set up test monitor and mock COM object."""
        self.monitor = ComServerProcessMonitor()
        self.mock_com_obj = MagicMock()
        self.mock_com_obj.SomeMethod.return_value = "result"
        self.mock_com_obj.some_property = "value"

    def tearDown(self):
        """Clean up monitor."""
        self.monitor.stop_monitoring()

    def test_tracked_com_object_creation(self):
        """Test creating a TrackedComObject."""
        tracked = TrackedComObject(
            self.mock_com_obj,
            pid=1234,
            monitor=self.monitor,
            clsid="{12345678-1234-1234-1234-123456789ABC}",
            progid="Test.Object",
        )

        self.assertEqual(tracked.server_pid, 1234)
        self.assertEqual(tracked.clsid, "{12345678-1234-1234-1234-123456789ABC}")
        self.assertEqual(tracked.progid, "Test.Object")
        self.assertIs(tracked._monitor, self.monitor)

    def test_tracked_com_object_delegation(self):
        """Test attribute delegation to wrapped COM object."""
        tracked = TrackedComObject(self.mock_com_obj, pid=1234, monitor=self.monitor)

        # Method call
        result = tracked.SomeMethod()
        self.assertEqual(result, "result")
        self.mock_com_obj.SomeMethod.assert_called_once()

        # Property access
        value = tracked.some_property
        self.assertEqual(value, "value")

    def test_tracked_com_object_server_info(self):
        """Test server_info property."""
        tracked = TrackedComObject(self.mock_com_obj, pid=1234, monitor=self.monitor)

        # Initially no process info
        self.assertIsNone(tracked.server_info)

        # Add process info to monitor
        info = ProcessInfo(pid=1234, image_name="test.exe")
        with self.monitor._lock:
            self.monitor._processes[1234] = info

        self.assertIs(tracked.server_info, info)

    def test_tracked_com_object_wait_server_exit(self):
        """Test wait_server_exit delegates to monitor."""
        tracked = TrackedComObject(self.mock_com_obj, pid=1234, monitor=self.monitor)

        with patch.object(self.monitor, "wait_for_exit", return_value=0) as mock_wait:
            result = tracked.wait_server_exit(timeout=5.0)
            self.assertEqual(result, 0)
            mock_wait.assert_called_once_with(1234, 5.0)

    def test_tracked_com_object_kill_server(self):
        """Test kill_server delegates to monitor."""
        tracked = TrackedComObject(self.mock_com_obj, pid=1234, monitor=self.monitor)

        with patch.object(self.monitor, "terminate", return_value=True) as mock_term:
            result = tracked.kill_server(force=True, exit_code=2)
            self.assertTrue(result)
            mock_term.assert_called_once_with(1234, 2)

    def test_tracked_com_object_is_server_running(self):
        """Test is_server_running property."""
        tracked = TrackedComObject(self.mock_com_obj, pid=1234, monitor=self.monitor)

        # No process info
        self.assertFalse(tracked.is_server_running())

        # Add running process
        info = ProcessInfo(pid=1234)
        with self.monitor._lock:
            self.monitor._processes[1234] = info

        self.assertTrue(tracked.is_server_running())

        # Add stopped process
        info.end_time = datetime.datetime.now()
        info.exit_code = 0
        self.assertFalse(tracked.is_server_running())

    def test_tracked_com_object_get_server_exceptions(self):
        """Test get_server_exceptions."""
        tracked = TrackedComObject(self.mock_com_obj, pid=1234, monitor=self.monitor)

        # No process info
        self.assertEqual(tracked.get_server_exceptions(), [])

        # Add process with exceptions
        info = ProcessInfo(pid=1234)
        info.add_exception({"code": 0x80000003, "name": "STATUS_BREAKPOINT"})
        with self.monitor._lock:
            self.monitor._processes[1234] = info

        exceptions = tracked.get_server_exceptions()
        self.assertEqual(len(exceptions), 1)
        self.assertEqual(exceptions[0]["code"], 0x80000003)

    def test_tracked_com_object_repr(self):
        """Test string representation."""
        tracked = TrackedComObject(
            self.mock_com_obj,
            pid=1234,
            monitor=self.monitor,
            clsid="{12345678-1234-1234-1234-123456789ABC}",
            progid="Test.Object",
        )
        repr_str = repr(tracked)
        self.assertIn("1234", repr_str)
        self.assertIn("Test.Object", repr_str)
        self.assertIn("stopped", repr_str)  # No process info = stopped


class TestGlobalMonitor(unittest.TestCase):
    """Tests for global monitor functions."""

    def tearDown(self):
        """Reset global monitor after each test."""
        set_global_monitor(None)

    def test_get_global_monitor_creates_instance(self):
        """Test get_global_monitor creates a monitor."""
        monitor = get_global_monitor()
        self.assertIsInstance(monitor, ComServerProcessMonitor)

    def test_get_global_monitor_returns_same_instance(self):
        """Test get_global_monitor returns singleton."""
        monitor1 = get_global_monitor()
        monitor2 = get_global_monitor()
        self.assertIs(monitor1, monitor2)

    def test_set_global_monitor(self):
        """Test set_global_monitor replaces instance."""
        get_global_monitor()  # Create initial instance
        monitor2 = ComServerProcessMonitor()
        set_global_monitor(monitor2)
        self.assertIs(get_global_monitor(), monitor2)
        monitor2.stop_monitoring()

    def test_set_global_monitor_none(self):
        """Test set_global_monitor(None) clears instance."""
        get_global_monitor()  # Create one
        set_global_monitor(None)
        # Next call should create new instance
        monitor = get_global_monitor()
        self.assertIsInstance(monitor, ComServerProcessMonitor)
        monitor.stop_monitoring()


class TestCreateObjectWithTracking(unittest.TestCase):
    """Tests for CreateObjectWithTracking function."""

    def setUp(self):
        """Set up test monitor."""
        self.monitor = ComServerProcessMonitor()
        set_global_monitor(self.monitor)

    def tearDown(self):
        """Clean up."""
        self.monitor.stop_monitoring()
        set_global_monitor(None)

    @patch("comtypes.client.CreateObject")
    def test_create_object_with_tracking(self, mock_create):
        """Test CreateObjectWithTracking wraps COM object."""
        mock_com_obj = MagicMock()
        mock_create.return_value = mock_com_obj

        tracked = CreateObjectWithTracking("Test.ProgID", monitor=self.monitor)

        self.assertIsInstance(tracked, TrackedComObject)
        self.assertIs(tracked._obj, mock_com_obj)
        self.assertEqual(tracked.progid, "Test.ProgID")
        mock_create.assert_called_once()

    @patch("comtypes.client.CreateObject")
    def test_create_object_with_tracking_clsid(self, mock_create):
        """Test CreateObjectWithTracking extracts CLSID from ProgID."""
        mock_com_obj = MagicMock()
        mock_create.return_value = mock_com_obj

        # GUID.from_progid is a classmethod, patch it on the class
        with patch.object(GUID, "from_progid", classmethod(lambda cls, progid: GUID("{12345678-1234-1234-1234-123456789ABC}"))):
            tracked = CreateObjectWithTracking("Test.ProgID", monitor=self.monitor)

            self.assertEqual(tracked.clsid, "{12345678-1234-1234-1234-123456789ABC}")


class TestGetActiveObjectWithTracking(unittest.TestCase):
    """Tests for GetActiveObjectWithTracking function."""

    def setUp(self):
        """Set up test monitor."""
        self.monitor = ComServerProcessMonitor()
        set_global_monitor(self.monitor)

    def tearDown(self):
        """Clean up."""
        self.monitor.stop_monitoring()
        set_global_monitor(None)

    @patch("comtypes.client.GetActiveObject")
    def test_get_active_object_with_tracking(self, mock_get_active):
        """Test GetActiveObjectWithTracking wraps COM object."""
        mock_com_obj = MagicMock()
        mock_get_active.return_value = mock_com_obj

        # GUID.from_progid is a classmethod, patch it on the class
        with patch.object(GUID, "from_progid", classmethod(lambda cls, progid: GUID("{12345678-1234-1234-1234-123456789ABC}"))):
            tracked = GetActiveObjectWithTracking("Test.ProgID", monitor=self.monitor)

            self.assertIsInstance(tracked, TrackedComObject)
            self.assertIs(tracked._obj, mock_com_obj)
            self.assertEqual(tracked.progid, "Test.ProgID")
            self.assertEqual(tracked.clsid, "{12345678-1234-1234-1234-123456789ABC}")


# Import datetime for tests that need it
import datetime

if __name__ == "__main__":
    unittest.main()
