#!/usr/bin/env python
"""Test H4 hypothesis: gc.collect() before CoUninitialize() reduces exceptions."""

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


def patched_shutdown_gc_first(func=comtypes._CoUninitialize, _debug=comtypes.logger.debug):
    """Patched shutdown: gc.collect() BEFORE CoUninitialize()."""
    _debug("Calling CoUninitialize() (PATCHED: gc.collect() first)")
    # Run garbage collection first
    gc.collect()
    # Then uninitialize
    if __debug__:
        func()
    else:
        try:
            func()
        except OSError:
            pass
    # Set flag AFTER (original order)
    if _cominterface_meta is not None:
        _cominterface_meta._com_shutting_down = True
    _debug("CoUninitialize() done.")


class H4FixTest(unittest.TestCase):
    """Test H4: gc.collect() before CoUninitialize reduces exceptions."""
    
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
    
    def test_original_shutdown(self):
        """Test with original shutdown (no gc.collect)."""
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            globals()['_test_obj'] = obj
        except Exception as e:
            print(f"Could not create out-of-proc object: {e}", file=sys.stderr)
    
    def test_gc_before_shutdown(self):
        """Test with gc.collect() before CoUninitialize."""
        import atexit
        # Unregister original _shutdown
        try:
            atexit.unregister(original_shutdown)
        except Exception:
            pass
        # Register patched
        atexit.register(patched_shutdown_gc_first)
        
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            globals()['_test_obj'] = obj
        except Exception as e:
            print(f"Could not create out-of-proc object: {e}", file=sys.stderr)


if __name__ == "__main__":
    unittest.main(verbosity=2)