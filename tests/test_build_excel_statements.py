import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def _sample_year_data():
    return {
        2020: {"revenue": 1_000_000_000.0, "cogs": 600_000_000.0,
               "operating_income": 200_000_000.0, "net_income": 150_000_000.0,
               "total_assets": 5_000_000_000.0},
        2021: {"revenue": 1_200_000_000.0, "cogs": 650_000_000.0,
               "operating_income": 250_000_000.0, "net_income": 180_000_000.0,
               "total_assets": 5_500_000_000.0},
    }


def test_build_excel_dart_and_edgar_produce_identical_sheet_structure(tmp_path):
    year_data = _sample_year_data()
    dart_path = build_excel(
        output_path=str(tmp_path / "dart.xlsx"), company="DART기업", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    edgar_path = build_excel(
        output_path=str(tmp_path / "edgar.xlsx"), company="EdgarCo", region="U",
        currency_original="USD", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1380.0, log=lambda *a, **k: None,
    )
    wb_dart = load_workbook(dart_path)
    wb_edgar = load_workbook(edgar_path)
    assert wb_dart.sheetnames == wb_edgar.sheetnames
    ws_dart = wb_dart["Income Statement"]
    ws_edgar = wb_edgar["Income Statement"]
    # Row labels (column A) must match exactly between DART and EDGAR outputs —
    # proof both now render from the same IS_LAYOUT.
    dart_labels = [ws_dart.cell(row=r, column=1).value for r in range(3, 15)]
    edgar_labels = [ws_edgar.cell(row=r, column=1).value for r in range(3, 15)]
    assert dart_labels == edgar_labels


def test_build_excel_income_statement_has_correct_revenue_value(tmp_path):
    year_data = _sample_year_data()
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    # revenue is the first data row (row 3); values are in KRW millions (UNIT_DIVISOR)
    assert ws.cell(row=3, column=2).value == 1000.0  # 1_000_000_000 / 1_000_000
    assert ws.cell(row=3, column=3).value == 1200.0
