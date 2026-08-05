"""Golden-dataset diff logic — shared by run_evals.py and discover_accounts.py
(ADR 0015: 'the two paths can't drift apart')."""
from __future__ import annotations

from typing import Optional


def values_match_within_tolerance(actual: Optional[float], expected: Optional[float],
                                   tolerance_pct: float = 0.1) -> bool:
    if actual is None and expected is None:
        return True
    if actual is None or expected is None:
        return False
    if expected == 0:
        return actual == 0
    diff_pct = abs(actual - expected) / abs(expected) * 100
    return diff_pct <= tolerance_pct


def diff_extraction(actual: dict, expected: dict, tolerance_pct: float = 0.1) -> list[dict]:
    """Returns a list of mismatches: [{"key", "actual", "expected"}], empty if
    everything in `expected` matches within tolerance."""
    mismatches = []
    for key, expected_val in expected.items():
        actual_val = actual.get(key)
        if not values_match_within_tolerance(actual_val, expected_val, tolerance_pct):
            mismatches.append({"key": key, "actual": actual_val, "expected": expected_val})
    return mismatches
