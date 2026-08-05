import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
from modules.financial_metrics import calc_metrics


def test_calc_metrics_annual_mode_unchanged_growth_and_roa():
    df = pd.DataFrame({
        2023: {"revenue": 1000.0, "net_income": 100.0, "total_assets": 2000.0},
        2024: {"revenue": 1100.0, "net_income": 120.0, "total_assets": 2200.0},
    }).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["매출성장률(%)", 2024] == 10.0
    assert result.loc["ROA(%)", 2024] == round(120.0 / 2200.0 * 100, 2)


def test_calc_metrics_dedupes_fcf_ratio_label():
    df = pd.DataFrame({2024: {"revenue": 1000.0, "operating_cashflow": 200.0, "capex": -50.0}}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert "FCF비율(%)" in result.index
    assert "잉여현금흐름비율(%)" not in result.index


def test_calc_metrics_quarterly_growth_is_yoy_same_quarter_not_qoq():
    df = pd.DataFrame({
        (2023, 2): {"revenue": 1000.0},
        (2024, 1): {"revenue": 1300.0},
        (2024, 2): {"revenue": 1100.0},
    }).T
    result = calc_metrics(df)
    # YoY: (2024,2) vs (2023,2) = (1100-1000)/1000 = 10%, NOT vs (2024,1) which would be QoQ
    assert result.loc["매출성장률(%)", (2024, 2)] == 10.0


def test_calc_metrics_quarterly_roa_uses_ttm_net_income():
    df = pd.DataFrame({
        (2023, 3): {"net_income": 10.0, "total_assets": 2000.0},
        (2023, 4): {"net_income": 15.0, "total_assets": 2050.0},
        (2024, 1): {"net_income": 20.0, "total_assets": 2100.0},
        (2024, 2): {"net_income": 25.0, "total_assets": 2200.0},
    }).T
    result = calc_metrics(df)
    ttm_ni = 10.0 + 15.0 + 20.0 + 25.0  # 70.0
    expected_roa = round(ttm_ni / 2200.0 * 100, 2)  # current period's total_assets, not TTM'd
    assert result.loc["ROA(%)", (2024, 2)] == expected_roa


def test_calc_metrics_quarterly_dio_uses_ttm_cogs_not_single_quarter():
    df = pd.DataFrame({
        (2023, 3): {"cogs": 100.0, "inventory": 50.0},
        (2023, 4): {"cogs": 110.0, "inventory": 55.0},
        (2024, 1): {"cogs": 120.0, "inventory": 60.0},
        (2024, 2): {"cogs": 130.0, "inventory": 65.0},
    }).T
    result = calc_metrics(df)
    ttm_cogs = 100.0 + 110.0 + 120.0 + 130.0  # 460.0
    expected_dio = round(65.0 / ttm_cogs * 365, 1)  # current period's inventory ÷ TTM cogs
    assert result.loc["DIO(일)", (2024, 2)] == expected_dio
