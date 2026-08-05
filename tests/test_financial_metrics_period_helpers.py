import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
from modules.financial_metrics import (
    is_quarterly_period, prior_growth_period, trailing_quarters, ttm_value,
)


def test_is_quarterly_period():
    assert is_quarterly_period((2024, 1)) is True
    assert is_quarterly_period(2024) is False


def test_prior_growth_period_annual_is_year_minus_one():
    assert prior_growth_period(2024) == 2023


def test_prior_growth_period_quarterly_is_same_quarter_prior_year():
    assert prior_growth_period((2024, 2)) == (2023, 2)


def test_trailing_quarters_within_same_year():
    assert trailing_quarters((2024, 4)) == [(2024, 1), (2024, 2), (2024, 3), (2024, 4)]


def test_trailing_quarters_spans_year_boundary():
    assert trailing_quarters((2024, 2)) == [(2023, 3), (2023, 4), (2024, 1), (2024, 2)]


def test_ttm_value_annual_mode_returns_single_period_value():
    df = pd.DataFrame({2023: {"net_income": 100.0}, 2024: {"net_income": 120.0}}).T
    df.index.name = "year"
    assert ttm_value(df, 2024, "net_income") == 120.0


def test_ttm_value_quarterly_mode_sums_trailing_four():
    df = pd.DataFrame({
        (2023, 3): {"net_income": 10.0}, (2023, 4): {"net_income": 15.0},
        (2024, 1): {"net_income": 20.0}, (2024, 2): {"net_income": 25.0},
    }).T
    assert ttm_value(df, (2024, 2), "net_income") == 70.0


def test_ttm_value_quarterly_mode_missing_quarter_returns_none():
    df = pd.DataFrame({
        (2024, 1): {"net_income": 20.0}, (2024, 2): {"net_income": 25.0},
    }).T
    # (2023,3) and (2023,4) are missing from the index entirely
    assert ttm_value(df, (2024, 2), "net_income") is None
