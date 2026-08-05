import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from evals.diff import values_match_within_tolerance, diff_extraction


def test_values_match_within_tolerance_exact():
    assert values_match_within_tolerance(1000.0, 1000.0) is True


def test_values_match_within_tolerance_small_drift_ok():
    # 0.05% drift, within default 0.1% tolerance
    assert values_match_within_tolerance(1000.5, 1000.0) is True


def test_values_match_within_tolerance_large_drift_fails():
    assert values_match_within_tolerance(1050.0, 1000.0) is False


def test_values_match_within_tolerance_both_none_matches():
    assert values_match_within_tolerance(None, None) is True


def test_values_match_within_tolerance_one_none_fails():
    assert values_match_within_tolerance(None, 1000.0) is False
    assert values_match_within_tolerance(1000.0, None) is False


def test_diff_extraction_no_mismatches():
    actual = {"revenue": 1000.0, "net_income": 100.0}
    expected = {"revenue": 1000.0, "net_income": 100.0}
    assert diff_extraction(actual, expected) == []


def test_diff_extraction_reports_mismatch_with_details():
    actual = {"revenue": 1050.0, "net_income": 100.0}
    expected = {"revenue": 1000.0, "net_income": 100.0}
    result = diff_extraction(actual, expected)
    assert len(result) == 1
    assert result[0]["key"] == "revenue"
    assert result[0]["actual"] == 1050.0
    assert result[0]["expected"] == 1000.0


def test_diff_extraction_reports_missing_key_as_mismatch():
    actual = {"revenue": 1000.0}
    expected = {"revenue": 1000.0, "net_income": 100.0}
    result = diff_extraction(actual, expected)
    assert len(result) == 1
    assert result[0]["key"] == "net_income"
    assert result[0]["actual"] is None
