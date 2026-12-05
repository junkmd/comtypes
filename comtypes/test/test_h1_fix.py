#!/usr/bin/env python
"""Test H1 hypothesis: setting _com_shutting_down = True BEFORE CoUninitialize() reduces exceptions."""

import sys
import os
import gc
import time
import unittest
import faulthandler

# Enable faulthandler
faulthandler.enable()

# Add src to path
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..'))

# Import VEH observer FIRST (before comtypes)
from comtypes.test.test_veh_observer import start_observer, get_observer

# Start observer before importing comtypes
observer = start_observer()

import comtypes
import comtypes.client
from comtypes._post_coinit.unknwn import _shutdown as original_shutdown
from comtypes._post_coinit.unknwn import _cominterface_meta


def patched_shutdown(func=comtypes._CoUninitialize, _debug=comtypes.logger.debug):
    """Patched shutdown: set _com_shutting_down = True BEFORE CoUninitialize()."""
    _debug("Calling CoUninitialize() (PATCHED: flag first)")
    # Set flag FIRST
    if _cominterface_meta is not None:
        _cominterface_meta._com_shutting_down = True
    # Then uninitialize
    if __debug__:
        func()
    else:
        try:
            func()
        except OSError:
            pass
    _debug("CoUninitialize() done.")


class H1FixTest(unittest.TestCase):
    """Test H1: setting _com_shutting_down before CoUninitialize reduces exceptions."""
    
    @classmethod
    def setUpClass(cls):
        cls.observer = observer
    
    def setUp(self):
        """Clear records before each test."""
        self.observer._records.clear()
        gc.collect()
        time.sleep(0.1)
    
    def tearDown(self):
        """Report summary after each test."""
        gc.collect()
        time.sleep(0.1)
        summary = self.observer.get_summary()
        print(f"\n--- VEH Summary for {self._testMethodName} ---", file=sys.stderr)
        print(f"Total exceptions: {summary['total']}", file=sys.stderr)
        print(f"In _shutdown: {summary['in_shutdown']}", file=sys.stderr)
        print(f"Noise exceptions: {summary['noise']}", file=sys.stderr)
        print(f"By code:", file=sys.stderr)
        for code, count in sorted(summary["by_code"].items()):
            noise_marker = " (noise)" if code in {0xE06D7363, 0x406D1388, 0x40010006} else ""
            print(f"  0x{code:08X}: {count}{noise_marker}", file=sys.stderr)
        print(f"By thread:", file=sys.stderr)
        for tid, count in sorted(summary["by_thread"].items()):
            print(f"  Thread {tid}: {count}", file=sys.stderr)
        
        if 0x80010108 in summary["by_code"]:
            print(f"*** 0x80010108 (RPC_E_DISCONNECTED) OBSERVED: {summary['by_code'][0x80010108]} times ***", file=sys.stderr)
    
    def test_original_shutdown_order(self):
        """Test with original shutdown order (CoUninitialize then flag)."""
        # Use original shutdown - it's already registered by comtypes import
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            globals()['_test_obj'] = obj
        except Exception as e:
            print(f"Could not create out-of-proc object: {e}", file=sys.stderr)
    
    def test_patched_shutdown_order(self):
        """Test with patched shutdown order (flag then CoUninitialize)."""
        import atexit
        # Unregister original _shutdown
        try:
            atexit.unregister(original_shutdown)
        except Exception:
            pass
        # Register patched
        atexit.register(patched_shutdown)
        
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            globals()['_test_obj'] = obj
        except Exception as e:
            print(f"Could not create out-of-proc object: {e}", file=sys.stderr)


if __name__ == "__main__":
    unittest.main(verbosity=2)