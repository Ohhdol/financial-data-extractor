import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def test_end_to_end_all_sheets_present_no_yahoo_no_formulas(tmp_path):
    year_data = {
        2022: {"revenue": 500_000_000.0, "cogs": 300_000_000.0,
               "operating_income": 100_000_000.0, "net_income": 80_000_000.0,
               "total_assets": 2_000_000_000.0, "stockholders_equity": 1_200_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "e2e.xlsx"), company="종단테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2022],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        include_sap_analysis=False,
    )
    wb = load_workbook(path)
    expected = {"Cover", "Income Statement", "Balance Sheet", "Cash Flow", "Financial Metrics"}
    assert expected.issubset(set(wb.sheetnames))
    assert "SAP Value Proposition" not in wb.sheetnames  # include_sap_analysis=False
    all_values = [str(c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.value]
    assert not any("Yahoo" in v for v in all_values)
    assert not any(v.startswith("=") for v in all_values if isinstance(v, str))
