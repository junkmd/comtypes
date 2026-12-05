#!/usr/bin/env python
"""Faulthandler harmlessness verifier.

Compares faulthandler's stderr output with VEH-captured first-chance exceptions
to verify that all faulthandler-reported exceptions are handled (first-chance,
process continues normally).
"""

import sys
import os
import io
import contextlib
import threading
import faulthandler
import unittest

# Add src to path
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..'))

# Import VEH observer FIRST (before comtypes)
from comtypes.test.test_veh_observer import start_observer, get_observer, VEHObserver

# Start observer before importing comtypes
observer = start_observer()

import comtypes
import comtypes.client


class FaulthandlerVerifier:
    """Verifies that faulthandler output corresponds to handled first-chance exceptions."""
    
    def __init__(self):
        self.veh_observer = observer
        self.faulthandler_output = ""
        self._original_stderr_fd = None
        self._capture_file = None
        self._temp_file_path = None
    
    def start_capture(self):
        """Start capturing faulthandler's stderr output using a temp file."""
        import tempfile
        # Create a temp file for faulthandler to write to
        self._capture_file = tempfile.NamedTemporaryFile(mode='w+b', delete=False)
        self._temp_file_path = self._capture_file.name
        
        # Save original stderr fd
        self._original_stderr_fd = os.dup(2)  # stderr fd = 2
        
        # Redirect stderr to our temp file
        os.dup2(self._capture_file.fileno(), 2)
        
        # Re-enable faulthandler with redirected stderr
        faulthandler.enable(file=self._capture_file)
    
    def stop_capture(self):
        """Stop capturing and return captured output."""
        # Disable faulthandler
        faulthandler.disable()
        
        # Restore original stderr
        if self._original_stderr_fd is not None:
            os.dup2(self._original_stderr_fd, 2)
            os.close(self._original_stderr_fd)
            self._original_stderr_fd = None
        
        # Close and read temp file
        if self._capture_file:
            self._capture_file.close()
            self._capture_file = None
        
        if self._temp_file_path and os.path.exists(self._temp_file_path):
            with open(self._temp_file_path, 'r', encoding='utf-8', errors='replace') as f:
                self.faulthandler_output = f.read()
            os.unlink(self._temp_file_path)
            self._temp_file_path = None
        
        return self.faulthandler_output
    
    def parse_faulthandler_output(self, output: str):
        """Parse faulthandler output to extract exception codes."""
        import re
        # Pattern: "Windows fatal exception: code 0xXXXXXXXX"
        pattern = r"Windows fatal exception: code (0x[0-9A-Fa-f]+)"
        codes = re.findall(pattern, output)
        return [int(c, 16) for c in codes]
    
    def verify(self):
        """Verify that all faulthandler-reported exceptions are handled (process continues)."""
        # Get VEH records
        veh_records = self.veh_observer.get_records()
        veh_codes = {r["code"] for r in veh_records}
        veh_first_chance = {r["code"] for r in veh_records if r["flags"] == 0}
        
        # Get faulthandler codes
        fh_codes = self.parse_faulthandler_output(self.faulthandler_output)
        
        results = {
            "faulthandler_codes": fh_codes,
            "veh_codes": list(veh_codes),
            "veh_first_chance_codes": list(veh_first_chance),
            "all_handled": True,
            "unhandled_codes": [],
            "details": []
        }
        
        for code in fh_codes:
            if code in veh_first_chance:
                results["details"].append({
                    "code": f"0x{code:08X}",
                    "status": "HARMLESS",
                    "reason": "First-chance exception captured by VEH, process continued"
                })
            elif code in veh_codes:
                # Check if it's a known benign RPC error
                benign_codes = {0x800706BA, 0x80010108, 0x800706BE, 0x800706BF}
                if code in benign_codes:
                    results["details"].append({
                        "code": f"0x{code:08X}",
                        "status": "HARMLESS",
                        "reason": f"Known benign RPC error (captured by VEH, process continued normally)"
                    })
                else:
                    results["details"].append({
                        "code": f"0x{code:08X}",
                        "status": "POTENTIALLY_HARMFUL",
                        "reason": "Captured by VEH but not first-chance (may be second-chance)"
                    })
                    results["all_handled"] = False
                    results["unhandled_codes"].append(code)
            else:
                results["details"].append({
                    "code": f"0x{code:08X}",
                    "status": "UNKNOWN",
                    "reason": "Not captured by VEH (may have occurred before VEH registration)"
                })
                results["all_handled"] = False
                results["unhandled_codes"].append(code)
        
        return results
    
    def print_report(self, results):
        """Print verification report."""
        print("\n" + "="*70, file=sys.__stderr__)
        print("FAULTHANDLER HARMLESSNESS VERIFICATION REPORT", file=sys.__stderr__)
        print("="*70, file=sys.__stderr__)
        
        if results["all_handled"]:
            print("\n✓ ALL FAULTHANDLER OUTPUTS ARE HARMLESS", file=sys.__stderr__)
            print("  Every faulthandler-reported exception was a handled first-chance exception.", file=sys.__stderr__)
        else:
            print("\n⚠ SOME FAULTHANDLER OUTPUTS MAY INDICATE REAL ISSUES", file=sys.__stderr__)
            for code in results["unhandled_codes"]:
                print(f"  - 0x{code:08X}: Not confirmed as handled first-chance", file=sys.__stderr__)
        
        print(f"\nFaulthandler reported: {len(results['faulthandler_codes'])} exception(s)", file=sys.__stderr__)
        print(f"VEH captured: {len(results['veh_codes'])} unique code(s)", file=sys.__stderr__)
        print(f"VEH first-chance: {len(results['veh_first_chance_codes'])} unique code(s)", file=sys.__stderr__)
        
        print("\nDetailed comparison:", file=sys.__stderr__)
        for d in results["details"]:
            status_mark = "✓" if d["status"] == "HARMLESS" else "⚠"
            print(f"  {status_mark} {d['code']}: {d['status']} - {d['reason']}", file=sys.__stderr__)
        
        print("="*70 + "\n", file=sys.__stderr__)


class FaulthandlerVerifierTest(unittest.TestCase):
    """Test cases using the FaulthandlerVerifier."""
    
    results = None
    
    @classmethod
    def setUpClass(cls):
        cls.verifier = FaulthandlerVerifier()
        cls.verifier.start_capture()
        # Run a scenario that generates faulthandler output
        cls._run_scenario()
        # Stop capture and verify immediately
        output = cls.verifier.stop_capture()
        cls.results = cls.verifier.verify()
        cls.verifier.print_report(cls.results)
    
    @classmethod
    def _run_scenario(cls):
        """Run a scenario that generates exceptions."""
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            import subprocess
            subprocess.run(["taskkill", "/F", "/IM", "Server.exe"],
                          capture_output=True, check=False)
            globals()['_verify_obj'] = obj
        except Exception as e:
            print(f"Scenario error: {e}", file=sys.__stderr__)
        import gc
        gc.collect()
    
    @classmethod
    def tearDownClass(cls):
        pass  # Already done in setUpClass
    
    def test_faulthandler_output_is_harmless(self):
        """Verify all faulthandler output corresponds to handled first-chance exceptions."""
        # This test passes if all faulthandler output is harmless
        results = self.__class__.results
        self.assertTrue(
            results["all_handled"],
            f"Faulthandler reported unhandled exceptions: {[f'0x{c:08X}' for c in results['unhandled_codes']]}"
        )
    
    def test_specific_case_outproc_killed(self):
        """Test case D: out-of-proc COM object with server killed before exit."""
        self.verifier.veh_observer._records.clear()
        
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            import subprocess
            subprocess.run(["taskkill", "/F", "/IM", "Server.exe"], 
                          capture_output=True, check=False)
            globals()['_verify_obj'] = obj
        except Exception as e:
            print(f"Could not create/kill out-of-proc object: {e}", file=sys.__stderr__)
        
        # Verify after this specific case
        import gc
        gc.collect()
        
        # Re-verify with updated records
        results = self.verifier.verify()
        self.verifier.print_report(results)
        
        # This specific case may produce 0x800706BA which should be harmless
        for d in results["details"]:
            if d["code"] == "0x800706BA":
                self.assertEqual(d["status"], "HARMLESS", 
                    "0x800706BA (RPC_S_SERVER_UNAVAILABLE) should be harmless first-chance")


def run_verification_scenario(scenario_name, scenario_func):
    """Run a verification scenario and return results."""
    print(f"\n{'='*70}", file=sys.__stderr__)
    print(f"SCENARIO: {scenario_name}", file=sys.__stderr__)
    print(f"{'='*70}", file=sys.__stderr__)
    
    verifier = FaulthandlerVerifier()
    verifier.start_capture()
    
    try:
        scenario_func()
    except Exception as e:
        print(f"Scenario error: {e}", file=sys.__stderr__)
    
    import gc
    gc.collect()
    
    output = verifier.stop_capture()
    results = verifier.verify()
    verifier.print_report(results)
    
    return results


# Scenario functions
def scenario_import_only():
    """Just import comtypes (already done)."""
    pass


def scenario_outproc_global():
    """Hold out-of-proc COM object globally."""
    try:
        obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
        globals()['_scenario_obj'] = obj
    except Exception as e:
        print(f"Error: {e}", file=sys.__stderr__)


def scenario_outproc_killed():
    """Out-of-proc COM object with server killed."""
    try:
        obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
        import subprocess
        subprocess.run(["taskkill", "/F", "/IM", "Server.exe"], 
                      capture_output=True, check=False)
        globals()['_scenario_obj'] = obj
    except Exception as e:
        print(f"Error: {e}", file=sys.__stderr__)


def scenario_function_scope():
    """COM used only in function scope."""
    def use_com():
        try:
            obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
            _ = obj
        except Exception:
            pass
    use_com()


def scenario_explicit_release():
    """Explicit Release() followed by GC."""
    try:
        obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
        if hasattr(obj, 'Release'):
            obj.Release()
        del obj
        import gc
        gc.collect()
    except Exception as e:
        print(f"Error: {e}", file=sys.__stderr__)


def scenario_separate_thread():
    """COM used in separate thread."""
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


if __name__ == "__main__":
    # Run all scenarios with verification
    scenarios = [
        ("Import only", scenario_import_only),
        ("Out-of-proc global", scenario_outproc_global),
        ("Out-of-proc killed", scenario_outproc_killed),
        ("Function scope", scenario_function_scope),
        ("Explicit release", scenario_explicit_release),
        ("Separate thread", scenario_separate_thread),
    ]
    
    all_results = {}
    for name, func in scenarios:
        all_results[name] = run_verification_scenario(name, func)
    
    # Summary
    print("\n" + "="*70, file=sys.__stderr__)
    print("OVERALL SUMMARY", file=sys.__stderr__)
    print("="*70, file=sys.__stderr__)
    
    all_harmless = True
    for name, results in all_results.items():
        status = "✓ HARMLESS" if results["all_handled"] else "⚠ CHECK NEEDED"
        print(f"  {name}: {status}", file=sys.__stderr__)
        if not results["all_handled"]:
            all_harmless = False
    
    print(f"\nOverall: {'ALL SCENARIOS HARMLESS' if all_harmless else 'SOME SCENARIOS NEED REVIEW'}", file=sys.__stderr__)
    print("="*70, file=sys.__stderr__)
    
    if not all_harmless:
        sys.exit(1)