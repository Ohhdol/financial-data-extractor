import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def test_build_excel_quarterly_mode_uses_quarter_labels(tmp_path):
    quarterly_data = {
        (2024, 1): {"revenue": 1_000_000_000.0, "total_assets": 5_000_000_000.0},
        (2024, 2): {"revenue": 1_200_000_000.0, "total_assets": 5_300_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "q.xlsx"), company="분기테스트", region="K",
        currency_original="KRW", year_data={}, valid_years=[],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        quarterly_data=quarterly_data,
        quarterly_periods=[(2024, 1), (2024, 2)],
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    header_row = [c.value for c in ws[2]]
    assert "FY2024Q1" in header_row
    assert "FY2024Q2" in header_row


def test_build_excel_annual_mode_unaffected_by_quarterly_param(tmp_path):
    """Regression guard: Plan 2's annual-mode tests must still pass unchanged."""
    year_data = {2020: {"revenue": 1_000_000_000.0}}
    path = build_excel(
        output_path=str(tmp_path / "a.xlsx"), company="연간테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    header_row = [c.value for c in ws[2]]
    assert "FY2020" in header_row
