import gc
import unittest
from ctypes import c_void_p, cast
from unittest.mock import patch

from comtypes import hresult
from comtypes.client import PumpEvents, _events


class PumpEventsTest(unittest.TestCase):
    def test_removes_the_registered_callback_before_closing_the_event(self):
        operations = []
        callbacks = []
        close_handle = _events._CloseHandle

        def record_handler(handler, add):
            callbacks.append(handler)
            operations.append((add, cast(handler, c_void_p).value))
            return 1

        def record_close(handle):
            operations.append("close")
            return close_handle(handle)

        with (
            patch.object(_events, "_SetConsoleCtrlHandler", record_handler),
            patch.object(_events, "_CloseHandle", record_close),
        ):
            PumpEvents(0.001)
        address = cast(callbacks[0], c_void_p).value
        self.assertEqual(operations, [(1, address), (0, address), "close"])

    def test_other_hresult_failures_are_reported(self):
        invalid_argument = -2147024809
        with patch.object(
            _events, "_CoWaitForMultipleHandles", return_value=invalid_argument
        ):
            with self.assertRaises(OSError) as caught:
                PumpEvents(0.001)
        self.assertEqual(caught.exception.winerror, invalid_argument)

    def test_signaled_event_raises_keyboard_interrupt(self):
        with patch.object(_events, "_CoWaitForMultipleHandles", return_value=0):
            with self.assertRaises(KeyboardInterrupt):
                PumpEvents(0.001)

    def test_pump_events_doesnt_leak_cycles(self):
        gc.collect()
        for i in range(3):
            PumpEvents(0.05)
            ncycles = gc.collect()
            self.assertEqual(ncycles, 0)

    def test_timeout_returns_rpc_s_callpending(self):
        """Test that RPC_S_CALLPENDING (normal timeout) returns without error."""
        with patch.object(
            _events, "_CoWaitForMultipleHandles", return_value=hresult.RPC_S_CALLPENDING
        ) as mock_wait:
            # Should not raise any exception
            PumpEvents(0.001)
            mock_wait.assert_called_once()

    def test_handler_returns_zero_for_non_ctrl_c_events(self):
        """Test that HandlerRoutine returns 0 (not handled) for non-CTRL_C_EVENT signals."""
        # We need to test the internal HandlerRoutine behavior
        # by checking what happens when different control events are received
        handled_events = []

        def mock_set_console_ctrl_handler(handler, add):
            if add:
                # Simulate different control events being sent to the handler
                for event_type in [
                    _events.CTRL_BREAK_EVENT,
                    _events.CTRL_CLOSE_EVENT,
                    _events.CTRL_LOGOFF_EVENT,
                    _events.CTRL_SHUTDOWN_EVENT,
                ]:
                    result = handler(event_type)
                    handled_events.append((event_type, result))
            return 1

        with patch.object(
            _events, "_SetConsoleCtrlHandler", side_effect=mock_set_console_ctrl_handler
        ):
            with patch.object(
                _events,
                "_CoWaitForMultipleHandles",
                return_value=hresult.RPC_S_CALLPENDING,
            ):
                PumpEvents(0.001)

        # All non-CTRL_C_EVENT events should return 0 (not handled)
        for event_type, result in handled_events:
            self.assertEqual(
                result, 0, f"Event {event_type} should return 0 (not handled)"
            )

    def test_handler_returns_one_for_ctrl_c_event(self):
        """Test that HandlerRoutine returns 1 (handled) for CTRL_C_EVENT and sets the event."""
        set_event_called = False
        original_set_event = _events._SetEvent

        def mock_set_event(handle):
            nonlocal set_event_called
            set_event_called = True
            return original_set_event(handle)

        handled_result = None

        def mock_set_console_ctrl_handler(handler, add):
            nonlocal handled_result
            if add:
                handled_result = handler(_events.CTRL_C_EVENT)
            return 1

        with patch.object(
            _events, "_SetConsoleCtrlHandler", side_effect=mock_set_console_ctrl_handler
        ):
            with patch.object(_events, "_SetEvent", mock_set_event):
                with patch.object(
                    _events,
                    "_CoWaitForMultipleHandles",
                    return_value=hresult.RPC_S_CALLPENDING,
                ):
                    PumpEvents(0.001)

        self.assertEqual(handled_result, 1, "CTRL_C_EVENT should return 1 (handled)")
        self.assertTrue(set_event_called, "_SetEvent should be called for CTRL_C_EVENT")

    def test_create_event_called_with_correct_parameters(self):
        """Test that CreateEventA is called with correct parameters."""
        create_event_calls = []

        def mock_create_event(sa, manual_reset, initial_state, name):
            create_event_calls.append((sa, manual_reset, initial_state, name))
            return 12345  # fake handle

        with patch.object(_events, "_CreateEventA", side_effect=mock_create_event):
            with patch.object(
                _events,
                "_CoWaitForMultipleHandles",
                return_value=hresult.RPC_S_CALLPENDING,
            ):
                PumpEvents(0.001)

        self.assertEqual(len(create_event_calls), 1)
        sa, manual_reset, initial_state, name = create_event_calls[0]
        self.assertIsNone(sa, "Security attributes should be None")
        self.assertTrue(manual_reset, "Event should be manual reset")
        self.assertFalse(initial_state, "Event should be initially non-signaled")
        self.assertIsNone(name, "Event should be unnamed")

    def test_cowait_called_with_correct_parameters(self):
        """Test that CoWaitForMultipleHandles is called with correct parameters."""
        cowait_calls = []

        def mock_cowait(flags, timeout, handle_count, handles, index):
            cowait_calls.append((flags, timeout, handle_count, handles, index))
            return hresult.RPC_S_CALLPENDING

        with patch.object(
            _events, "_CoWaitForMultipleHandles", side_effect=mock_cowait
        ):
            PumpEvents(1.5)  # 1.5 seconds = 1500 ms

        self.assertEqual(len(cowait_calls), 1)
        flags, timeout, handle_count, handles, index = cowait_calls[0]
        self.assertEqual(flags, _events.COWAIT_DEFAULT)
        self.assertEqual(timeout, 1500, "Timeout should be converted to milliseconds")
        self.assertEqual(handle_count, 1, "Should wait on exactly one handle")
        self.assertIsNotNone(handles, "Handles array should be provided")
        self.assertIsNotNone(index, "Index pointer should be provided")

    def test_close_handle_called_on_cleanup(self):
        """Test that CloseHandle is called even when CoWaitForMultipleHandles fails."""
        close_handle_called = False
        original_close = _events._CloseHandle

        def mock_close(handle):
            nonlocal close_handle_called
            close_handle_called = True
            return original_close(handle)

        with patch.object(_events, "_CloseHandle", mock_close):
            with patch.object(
                _events,
                "_CoWaitForMultipleHandles",
                return_value=-2147418113,  # E_UNEXPECTED
            ):
                with self.assertRaises(OSError):
                    PumpEvents(0.001)

        self.assertTrue(close_handle_called, "CloseHandle should be called on error")

    def test_close_handle_called_on_keyboard_interrupt(self):
        """Test that CloseHandle is called when KeyboardInterrupt is raised."""
        close_handle_called = False
        original_close = _events._CloseHandle

        def mock_close(handle):
            nonlocal close_handle_called
            close_handle_called = True
            return original_close(handle)

        with patch.object(_events, "_CloseHandle", mock_close):
            with patch.object(_events, "_CoWaitForMultipleHandles", return_value=0):
                with self.assertRaises(KeyboardInterrupt):
                    PumpEvents(0.001)

        self.assertTrue(
            close_handle_called, "CloseHandle should be called on KeyboardInterrupt"
        )

    def test_set_console_ctrl_handler_removed_on_error(self):
        """Test that SetConsoleCtrlHandler is called with add=0 even when CoWaitForMultipleHandles fails."""
        handler_operations = []

        def mock_set_console_ctrl_handler(handler, add):
            handler_operations.append(("set_handler", add))
            return 1

        with patch.object(
            _events, "_SetConsoleCtrlHandler", side_effect=mock_set_console_ctrl_handler
        ):
            with patch.object(
                _events,
                "_CoWaitForMultipleHandles",
                return_value=-2147418113,  # E_UNEXPECTED
            ):
                with self.assertRaises(OSError):
                    PumpEvents(0.001)

        # Should have been called with add=1 (register) and add=0 (unregister)
        self.assertEqual(len(handler_operations), 2)
        self.assertEqual(
            handler_operations[0][1], 1, "First call should register handler"
        )
        self.assertEqual(
            handler_operations[1][1], 0, "Second call should unregister handler"
        )

    def test_set_console_ctrl_handler_removed_on_keyboard_interrupt(self):
        """Test that SetConsoleCtrlHandler is called with add=0 when KeyboardInterrupt is raised."""
        handler_operations = []

        def mock_set_console_ctrl_handler(handler, add):
            handler_operations.append(("set_handler", add))
            return 1

        with patch.object(
            _events, "_SetConsoleCtrlHandler", side_effect=mock_set_console_ctrl_handler
        ):
            with patch.object(_events, "_CoWaitForMultipleHandles", return_value=0):
                with self.assertRaises(KeyboardInterrupt):
                    PumpEvents(0.001)

        # Should have been called with add=1 (register) and add=0 (unregister)
        self.assertEqual(len(handler_operations), 2)
        self.assertEqual(
            handler_operations[0][1], 1, "First call should register handler"
        )
        self.assertEqual(
            handler_operations[1][1], 0, "Second call should unregister handler"
        )

    def test_zero_timeout(self):
        """Test that zero timeout is handled correctly."""
        cowait_calls = []

        def mock_cowait(flags, timeout, handle_count, handles, index):
            cowait_calls.append(timeout)
            return hresult.RPC_S_CALLPENDING

        with patch.object(
            _events, "_CoWaitForMultipleHandles", side_effect=mock_cowait
        ):
            PumpEvents(0)

        self.assertEqual(cowait_calls[0], 0, "Zero timeout should be passed as 0 ms")

    def test_negative_timeout(self):
        """Test that negative timeout is handled correctly (converted to negative ms)."""
        cowait_calls = []

        def mock_cowait(flags, timeout, handle_count, handles, index):
            cowait_calls.append(timeout)
            return hresult.RPC_S_CALLPENDING

        with patch.object(
            _events, "_CoWaitForMultipleHandles", side_effect=mock_cowait
        ):
            PumpEvents(-1)

        self.assertEqual(
            cowait_calls[0],
            -1000,
            "Negative timeout should be converted to negative ms",
        )

    def test_handler_routine_signature(self):
        """Test that the handler routine has the correct signature (BOOL, DWORD)."""
        # This test verifies the PHANDLER_ROUTINE type is correctly defined
        self.assertEqual(_events.PHANDLER_ROUTINE._argtypes_, (_events.DWORD,))
        self.assertEqual(_events.PHANDLER_ROUTINE._restype_, _events.BOOL)


if __name__ == "__main__":
    unittest.main()
