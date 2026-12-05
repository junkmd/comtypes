#!/usr/bin/env python
"""Run VEH observer self-test directly."""

import sys
sys.path.insert(0, 'd:/a/debug-in-gha/debug-in-gha/src')

import comtypes.test.test_veh_observer as t

print("Starting VEH observer...", file=sys.stderr)
t.start_observer()

print("Running self-test...", file=sys.stderr)
if t.self_test():
    print("Self-test PASSED", file=sys.stderr)
else:
    print("Self-test FAILED", file=sys.stderr)
    sys.exit(1)