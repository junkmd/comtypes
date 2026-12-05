#!/usr/bin/env python
"""Reproduction test cases WITHOUT faulthandler (simulating pytest -p no:faulthandler)."""

import sys
import os
import gc
import threading
import subprocess
import time
import unittest

# Explicitly disable faulthandler
import faulthandler
faulthandler.disable()

# Add src to path
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..'))

# Import VEH observer FIRST (before comtypes)
from comtypes.test.test_veh_observer import start_observer, get_observer

# Start observer before importing comtypes
observer = start_observer()

import comtypes
import comtypes.client


class ReproCasesNoFaulthandlerTest(unittest.TestCase):
    """Test cases for comtypes SEH exception reproduction WITHOUT faulthandler."""
    
    @classmethod
    def setUpClass(cls):
        """Observer already started at module level."""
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
    
    def test_case_a_import_only(self):
        """Case A: import comtypes only"""
        pass
    
    def test_case_c_outproc_global(self):
        """Case C: out-of-proc COM object held globally"""
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            globals()['_case_c_obj'] = obj
        except Exception as e:
            print(f"Case C: Could not create out-of-proc object: {e}", file=sys.stderr)
    
    def test_case_d_outproc_killed(self):
        """Case D: out-of-proc COM object with server killed before exit"""
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            subprocess.run(["taskkill", "/F", "/IM", "Server.exe"], 
                          capture_output=True, check=False)
            globals()['_case_d_obj'] = obj
        except Exception as e:
            print(f"Case D: Could not create/kill out-of-proc object: {e}", file=sys.stderr)
    
    def test_case_e_function_scope(self):
        """Case E: COM used only in function scope"""
        def use_com_locally():
            try:
                obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
                _ = obj
            except Exception:
                pass
        use_com_locally()
    
    def test_case_f_explicit_release(self):
        """Case F: explicit Release() followed by GC"""
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            if hasattr(obj, 'Release'):
                obj.Release()
            del obj
            gc.collect()
        except Exception as e:
            print(f"Case F: Error: {e}", file=sys.stderr)
    
    def test_case_g_separate_thread(self):
        """Case G: COM used in separate thread"""
        result = []
        
        def thread_func():
            try:
                comtypes.CoInitializeEx(comtypes.COINIT_APARTMENTTHREADED)
                obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
                result.append(obj)
                comtypes.CoUninitialize()
            except Exception as e:
                result.append(e)
        
        t = threading.Thread(target=thread_func)
        t.start()
        t.join()
        
        if result and isinstance(result[0], Exception):
            print(f"Case G: Thread error: {result[0]}", file=sys.stderr)


if __name__ == "__main__":
    unittest.main(verbosity=2)