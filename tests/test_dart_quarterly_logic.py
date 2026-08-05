import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from modules.dart_client import (
    generate_quarter_range, cumulative_reprt_code, prior_cumulative_quarter,
    standalone_value, format_quarter_label, STATEMENT_TYPE_FOR_KEY, needs_quarterly_subtraction,
)


def test_generate_quarter_range_single_year():
    assert generate_quarter_range(2023, 1, 2023, 4) == [
        (2023, 1), (2023, 2), (2023, 3), (2023, 4)
    ]


def test_generate_quarter_range_spans_years():
    assert generate_quarter_range(2023, 3, 2024, 2) == [
        (2023, 3), (2023, 4), (2024, 1), (2024, 2)
    ]


def test_generate_quarter_range_single_quarter():
    assert generate_quarter_range(2024, 1, 2024, 1) == [(2024, 1)]


def test_cumulative_reprt_code_mapping():
    assert cumulative_reprt_code(1) == "11013"
    assert cumulative_reprt_code(2) == "11012"
    assert cumulative_reprt_code(3) == "11014"
    assert cumulative_reprt_code(4) == "11011"


def test_prior_cumulative_quarter_q1_has_no_prior():
    assert prior_cumulative_quarter(2024, 1) is None


def test_prior_cumulative_quarter_q2_q3_q4():
    assert prior_cumulative_quarter(2024, 2) == (2024, 1)
    assert prior_cumulative_quarter(2024, 3) == (2024, 2)
    assert prior_cumulative_quarter(2024, 4) == (2024, 3)


def test_standalone_value_q1_no_subtraction():
    assert standalone_value(current=100.0, prior=None, needs_subtraction=False) == 100.0


def test_standalone_value_subtracts_when_needed():
    assert standalone_value(current=180.0, prior=100.0, needs_subtraction=True) == 80.0


def test_standalone_value_missing_data_returns_none():
    assert standalone_value(current=None, prior=100.0, needs_subtraction=True) is None
    assert standalone_value(current=180.0, prior=None, needs_subtraction=True) is None


def test_format_quarter_label():
    assert format_quarter_label(2024, 1) == "FY2024Q1"
    assert format_quarter_label(2023, 4) == "FY2023Q4"


def test_statement_type_classification_matches_known_keys():
    assert STATEMENT_TYPE_FOR_KEY["revenue"] == "IS"
    assert STATEMENT_TYPE_FOR_KEY["total_assets"] == "BS"
    assert STATEMENT_TYPE_FOR_KEY["operating_cashflow"] == "CF"
    assert STATEMENT_TYPE_FOR_KEY["stockholders_equity"] == "BS"


def test_needs_quarterly_subtraction_true_for_flow_accounts():
    assert needs_quarterly_subtraction("revenue") is True       # IS
    assert needs_quarterly_subtraction("operating_cashflow") is True  # CF
    assert needs_quarterly_subtraction("dda") is True            # CF


def test_needs_quarterly_subtraction_false_for_snapshot_accounts():
    assert needs_quarterly_subtraction("total_assets") is False       # BS
    assert needs_quarterly_subtraction("stockholders_equity") is False  # BS
    assert needs_quarterly_subtraction("current_liabilities") is False  # BS
