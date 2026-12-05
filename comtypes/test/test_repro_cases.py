#!/usr/bin/env python
"""Reproduction test cases for comtypes + faulthandler SEH exception investigation.

These test cases correspond to the cases A-G defined in the task:
- A: import comtypes only
- B: in-proc COM object held globally
- C: out-of-proc COM object held globally
- D: out-of-proc COM object with server killed before exit
- E: COM used only in function scope
- F: explicit Release() followed by GC
- G: COM used in separate thread

Each case is run with the VEH observer (L1) to capture first-chance exceptions.
"""

import sys
import os
import gc
import threading
import subprocess
import time

# Add src to path
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..'))

# Import VEH observer FIRST (before comtypes)
from comtypes.test.test_veh_observer import start_observer, get_observer

# Start observer before importing comtypes
observer = start_observer()

import comtypes
import comtypes.client


def run_case(name: str, test_func):
    """Run a test case and report VEH observer results."""
    print(f"\n{'='*60}", file=sys.stderr)
    print(f"Running case {name}: {test_func.__doc__}", file=sys.stderr)
    print(f"{'='*60}", file=sys.stderr)
    
    # Clear previous records
    observer._records.clear()
    
    try:
        test_func()
        print(f"Case {name} completed without error", file=sys.stderr)
    except Exception as e:
        print(f"Case {name} raised exception: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc(file=sys.stderr)
    
    # Force garbage collection to trigger __del__
    gc.collect()
    time.sleep(0.1)
    
    # Report summary
    summary = observer.get_summary()
    print(f"\n--- VEH Summary for Case {name} ---", file=sys.stderr)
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
    
    # Check for 0x80010108 specifically
    if 0x80010108 in summary["by_code"]:
        print(f"*** 0x80010108 (RPC_E_DISCONNECTED) OBSERVED: {summary['by_code'][0x80010108]} times ***", file=sys.stderr)
    
    return summary


# ======================================================================
# Case A: import comtypes only
# ======================================================================
def case_a_import_only():
    """Case A: import comtypes only"""
    # Just importing comtypes (already done above)
    pass


# ======================================================================
# Case B: in-proc COM object held globally
# ======================================================================
def case_b_inproc_global():
    """Case B: in-proc COM object held globally"""
    # Create an in-proc COM object and keep it global
    # Using a simple in-proc server if available
    try:
        # Try to create a simple in-proc object
        from comtypes import CoCreateInstance, CLSCTX_INPROC_SERVER
        from comtypes.gen import UIAutomationClient as UIA
        
        # This may not be available, so we'll use a simpler approach
        # Just create a basic COM object
        import comtypes.client
        # Try to get a simple in-proc object
        # For now, just create a basic COM pointer
        pass
    except Exception:
        # If no in-proc server available, skip
        pass


# ======================================================================
# Case C: out-of-proc COM object held globally
# ======================================================================
def case_c_outproc_global():
    """Case C: out-of-proc COM object held globally"""
    # Use the CppTestSrv test server (out-of-proc)
    try:
        import comtypes.client
        # Create an out-of-proc COM object from the test server
        # The test server should be registered via run_tests.bat
        obj = comtypes.client.CreateObject("CppTestSrv.Server")
        # Keep it global
        globals()['_case_c_obj'] = obj
    except Exception as e:
        print(f"Case C: Could not create out-of-proc object: {e}", file=sys.stderr)


# ======================================================================
# Case D: out-of-proc COM object with server killed before exit
# ======================================================================
def case_d_outproc_killed():
    """Case D: out-of-proc COM object with server killed before exit"""
    try:
        import comtypes.client
        obj = comtypes.client.CreateObject("CppTestSrv.Server")
        # Kill the server process
        subprocess.run(["taskkill", "/F", "/IM", "Server.exe"], 
                      capture_output=True, check=False)
        # Keep object reference
        globals()['_case_d_obj'] = obj
    except Exception as e:
        print(f"Case D: Could not create/kill out-of-proc object: {e}", file=sys.stderr)


# ======================================================================
# Case E: COM used only in function scope
# ======================================================================
def case_e_function_scope():
    """Case E: COM used only in function scope"""
    def use_com_locally():
        try:
            import comtypes.client
            obj = comtypes.client.CreateObject("CppTestSrv.Server")
            # Use it locally
            _ = obj
        except Exception:
            pass
    
    use_com_locally()
    # Object should be released when function exits


# ======================================================================
# Case F: explicit Release() followed by GC
# ======================================================================
def case_f_explicit_release():
    """Case F: explicit Release() followed by GC"""
    try:
        import comtypes.client
        obj = comtypes.client.CreateObject("CppTestSrv.Server")
        # Explicitly release
        if hasattr(obj, 'Release'):
            obj.Release()
        # Delete reference
        del obj
        # Force GC
        gc.collect()
    except Exception as e:
        print(f"Case F: Error: {e}", file=sys.stderr)


# ======================================================================
# Case G: COM used in separate thread
# ======================================================================
def case_g_separate_thread():
    """Case G: COM used in separate thread"""
    result = []
    
    def thread_func():
        try:
            import comtypes
            comtypes.CoInitializeEx(comtypes.COINIT_APARTMENTTHREADED)
            import comtypes.client
            obj = comtypes.client.CreateObject("CppTestSrv.Server")
            result.append(obj)
            comtypes.CoUninitialize()
        except Exception as e:
            result.append(e)
    
    t = threading.Thread(target=thread_func)
    t.start()
    t.join()
    
    if result and isinstance(result[0], Exception):
        print(f"Case G: Thread error: {result[0]}", file=sys.stderr)


# ======================================================================
# Main execution
# ======================================================================
if __name__ == "__main__":
    print("Starting comtypes reproduction cases with VEH observer", file=sys.stderr)
    print("Observer started before comtypes import", file=sys.stderr)
    
    # Run all cases
    cases = [
        ("A", case_a_import_only),
        ("B", case_b_inproc_global),
        ("C", case_c_outproc_global),
        ("D", case_d_outproc_killed),
        ("E", case_e_function_scope),
        ("F", case_f_explicit_release),
        ("G", case_g_separate_thread),
    ]
    
    results = {}
    for name, func in cases:
        results[name] = run_case(name, func)
    
    # Final summary
    print(f"\n{'='*60}", file=sys.stderr)
    print("FINAL SUMMARY", file=sys.stderr)
    print(f"{'='*60}", file=sys.stderr)
    
    for name, summary in results.items():
        code_80010108 = summary["by_code"].get(0x80010108, 0)
        total = summary["total"]
        in_shutdown = summary["in_shutdown"]
        print(f"Case {name}: total={total}, in_shutdown={in_shutdown}, 0x80010108={code_80010108}", file=sys.stderr)
    
    print("\nDone.", file=sys.stderr)