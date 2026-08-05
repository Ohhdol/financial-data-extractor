import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def test_build_excel_metrics_sheet_has_literal_revenue_growth_value(tmp_path):
    year_data = {
        2020: {"revenue": 1_000_000_000.0, "cogs": 600_000_000.0,
               "operating_income": 200_000_000.0, "net_income": 150_000_000.0,
               "total_assets": 5_000_000_000.0, "operating_cashflow": 220_000_000.0,
               "capex": -50_000_000.0},
        2021: {"revenue": 1_100_000_000.0, "cogs": 650_000_000.0,
               "operating_income": 220_000_000.0, "net_income": 160_000_000.0,
               "total_assets": 5_500_000_000.0, "operating_cashflow": 240_000_000.0,
               "capex": -55_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    all_cell_values = [c.value for row in ws.iter_rows() for c in row]
    # Cell must contain a literal float, not a formula string starting with "="
    formula_cells = [v for v in all_cell_values if isinstance(v, str) and v.startswith("=")]
    assert formula_cells == [], f"Found live formulas, expected literal values: {formula_cells}"
    # 매출성장률(%) for 2021 = (1100-1000)/1000 * 100 = 10.0
    row_labels = [ws.cell(row=r, column=1).value for r in range(1, ws.max_row + 1)]
    growth_row = next(r for r in range(1, ws.max_row + 1)
                       if ws.cell(row=r, column=1).value and "매출성장률" in ws.cell(row=r, column=1).value)
    # FY2021 is the second period column (column 3, since column 2 = FY2020)
    assert ws.cell(row=growth_row, column=3).value == 10.0


def test_build_excel_metrics_sheet_divides_currency_rows_by_unit_divisor(tmp_path):
    """KRW-denominated metric rows (e.g. 매출) must be divided by UNIT_DIVISOR (1e6)
    to match the sheet's '단위: 백만원' header, consistent with IS/BS/CF sheets.
    Percent/day-count rows must NOT be divided.
    """
    year_data = {
        2020: {"revenue": 1_000_000_000.0, "cogs": 600_000_000.0,
               "operating_income": 200_000_000.0, "net_income": 150_000_000.0,
               "total_assets": 5_000_000_000.0, "operating_cashflow": 220_000_000.0,
               "capex": -50_000_000.0},
        2021: {"revenue": 1_100_000_000.0, "cogs": 650_000_000.0,
               "operating_income": 220_000_000.0, "net_income": 160_000_000.0,
               "total_assets": 5_500_000_000.0, "operating_cashflow": 240_000_000.0,
               "capex": -55_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "out2.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]

    revenue_row = next(r for r in range(1, ws.max_row + 1)
                        if ws.cell(row=r, column=1).value == "매출")
    # column 2 = FY2020: raw revenue 1_000_000_000.0 / UNIT_DIVISOR (1e6) = 1000.0
    assert ws.cell(row=revenue_row, column=2).value == 1_000_000_000.0 / 1_000_000
    assert ws.cell(row=revenue_row, column=2).value != 1_000_000_000.0

    # Percent row must NOT be divided: still a plain percentage number like 10.0
    growth_row = next(r for r in range(1, ws.max_row + 1)
                       if ws.cell(row=r, column=1).value and "매출성장률" in ws.cell(row=r, column=1).value)
    assert ws.cell(row=growth_row, column=3).value == 10.0


def test_build_excel_interest_coverage_uses_ratio_format_not_pct():
    from openpyxl import load_workbook
    from modules.excel_builder import build_excel
    import tempfile, os as _os

    year_data = {2024: {"revenue": 1000.0, "operating_income": 200.0,
                         "interest_expense": 20.0, "net_income": 150.0,
                         "total_assets": 2000.0}}
    with tempfile.TemporaryDirectory() as tmp:
        path = build_excel(
            output_path=_os.path.join(tmp, "out.xlsx"), company="테스트", region="K",
            currency_original="KRW", year_data=year_data, valid_years=[2024],
            raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        )
        wb = load_workbook(path)
        ws = wb["Financial Metrics"]
        row_labels = {ws.cell(row=r, column=1).value: r for r in range(1, ws.max_row + 1)}
        r = row_labels["이자보상배율(x)"]
        assert ws.cell(row=r, column=2).number_format == "0.0x"
