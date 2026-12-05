#!/usr/bin/env python
"""Run faulthandler harmlessness verification across all scenarios."""

import sys
import os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..'))

from comtypes.test.test_faulthandler_verifier import (
    run_verification_scenario,
    scenario_outproc_killed,
    scenario_import_only,
    scenario_outproc_global,
    scenario_function_scope,
    scenario_explicit_release,
    scenario_separate_thread,
)

scenarios = [
    ('Import only', scenario_import_only),
    ('Out-of-proc global', scenario_outproc_global),
    ('Out-of-proc killed', scenario_outproc_killed),
    ('Function scope', scenario_function_scope),
    ('Explicit release', scenario_explicit_release),
    ('Separate thread', scenario_separate_thread),
]

all_results = {}
for name, func in scenarios:
    all_results[name] = run_verification_scenario(name, func)

print('\n' + '='*70)
print('OVERALL SUMMARY')
print('='*70)
all_harmless = True
for name, results in all_results.items():
    status = 'HARMLESS' if results['all_handled'] else 'CHECK NEEDED'
    print(f'  {name}: {status}')
    if not results['all_handled']:
        all_harmless = False
print(f'\nOverall: {"ALL HARMLESS" if all_harmless else "SOME NEED REVIEW"}')
print('='*70)

if not all_harmless:
    sys.exit(1)