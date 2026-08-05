# tests/test_calc_metrics_new_metrics.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
from modules.financial_metrics import calc_metrics, calc_ttm_ebitda


def _annual_row():
    return {
        "revenue": 1000.0, "cogs": 600.0, "gross_profit": 400.0, "sga": 150.0,
        "operating_income": 200.0, "net_income": 150.0,
        "stockholders_equity": 800.0, "total_liabilities": 500.0,
        "current_assets": 600.0, "current_liabilities": 300.0,
        "long_term_debt": 200.0, "short_term_debt": 50.0, "cash": 100.0,
        "interest_expense": 20.0, "dda": 80.0, "rd_expense": 40.0, "capex": -60.0,
    }


def test_calc_metrics_gross_margin_uses_reported_gross_profit():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["매출총이익률(%)", 2024] == round(400.0 / 1000.0 * 100, 2)


def test_calc_metrics_gross_margin_falls_back_to_revenue_minus_cogs():
    row = _annual_row()
    del row["gross_profit"]
    df = pd.DataFrame({2024: row}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["매출총이익률(%)", 2024] == round((1000.0 - 600.0) / 1000.0 * 100, 2)


def test_calc_metrics_net_margin():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["순이익률(%)", 2024] == round(150.0 / 1000.0 * 100, 2)


def test_calc_metrics_ebitda_and_margin():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["EBITDA", 2024] == 200.0 + 80.0
    assert result.loc["EBITDA마진(%)", 2024] == round((200.0 + 80.0) / 1000.0 * 100, 2)


def test_calc_metrics_roe_uses_ttm_net_income_over_current_equity():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["ROE(%)", 2024] == round(150.0 / 800.0 * 100, 2)


def test_calc_metrics_debt_ratio_and_current_ratio_no_ttm():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["부채비율(%)", 2024] == round(500.0 / 800.0 * 100, 2)
    assert result.loc["유동비율(%)", 2024] == round(600.0 / 300.0 * 100, 2)


def test_calc_metrics_interest_coverage_capex_rd_intensity():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["이자보상배율(x)", 2024] == round(200.0 / 20.0, 2)
    assert result.loc["CapEx집약도(%)", 2024] == round(60.0 / 1000.0 * 100, 2)
    assert result.loc["R&D집약도(%)", 2024] == round(40.0 / 1000.0 * 100, 2)


def test_calc_metrics_net_debt_no_ttm():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["순차입금", 2024] == (200.0 + 50.0) - 100.0


def test_calc_ttm_ebitda_annual_mode_returns_single_period():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    assert calc_ttm_ebitda(df, 2024) == 280.0


def test_calc_ttm_ebitda_quarterly_mode_sums_trailing_four():
    rows = {
        (2023, 3): {"operating_income": 40.0, "dda": 15.0},
        (2023, 4): {"operating_income": 45.0, "dda": 16.0},
        (2024, 1): {"operating_income": 50.0, "dda": 17.0},
        (2024, 2): {"operating_income": 55.0, "dda": 18.0},
    }
    df = pd.DataFrame(rows).T
    result = calc_ttm_ebitda(df, (2024, 2))
    expected = (40.0 + 15.0) + (45.0 + 16.0) + (50.0 + 17.0) + (55.0 + 18.0)
    assert result == expected
