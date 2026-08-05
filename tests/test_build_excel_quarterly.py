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


def test_build_excel_quarterly_with_sap_requested_does_not_crash(tmp_path):
    """Regression: quarterly mode passes year_data={} / valid_years=[], but the
    SAP checkbox used to stay live in the GUI, so include_sap_analysis=True
    reached _generate_sap_analysis, which does mx[valid_years[-1]] -> IndexError
    and no workbook at all. build_excel must skip the sheet gracefully."""
    quarterly_data = {
        (2024, 1): {"revenue": 1_000_000_000.0, "total_assets": 5_000_000_000.0},
        (2024, 2): {"revenue": 1_200_000_000.0, "total_assets": 5_300_000_000.0},
    }
    logged = []
    path = build_excel(
        output_path=str(tmp_path / "q_sap.xlsx"), company="분기테스트", region="K",
        currency_original="KRW", year_data={}, valid_years=[],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda msg, *a, **k: logged.append(msg),
        include_sap_analysis=True,
        quarterly_data=quarterly_data,
        quarterly_periods=[(2024, 1), (2024, 2)],
    )
    wb = load_workbook(path)
    assert "SAP Value Proposition" not in wb.sheetnames
    assert "Income Statement" in wb.sheetnames
    assert any("SAP" in m and "생략" in m for m in logged), (
        "skipping the SAP sheet must be logged, not silent"
    )


def test_build_excel_annual_mode_still_writes_sap_sheet(tmp_path):
    """Guard the other side of the new `include_sap_analysis and valid_years`
    condition: annual mode with SAP requested must still produce the sheet."""
    year_data = {2023: {"revenue": 9e11, "operating_income": 1e11, "net_income": 8e10},
                 2024: {"revenue": 1e12, "operating_income": 1.2e11, "net_income": 9e10}}
    path = build_excel(
        output_path=str(tmp_path / "a_sap.xlsx"), company="연간테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2023, 2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        include_sap_analysis=True,
    )
    wb = load_workbook(path)
    assert "SAP Value Proposition" in wb.sheetnames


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
