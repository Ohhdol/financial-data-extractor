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


def test_build_excel_normalizes_expense_sign_flip_across_years(tmp_path):
    """Regression test: 한국투자증권's real DART disclosures show cogs/sga as
    POSITIVE in FY2024 but NEGATIVE in FY2025 for the exact same line items —
    a filer-side presentation inconsistency, not a real sign change. Without
    normalization this made expense rows flip sign year-to-year for one
    company. Both years must render as the same positive magnitude."""
    year_data = {
        2024: {"revenue": 1_000_000_000.0, "cogs": 600_000_000.0,
               "sga": 100_000_000.0, "operating_income": 200_000_000.0,
               "net_income": 150_000_000.0, "total_assets": 5_000_000_000.0},
        2025: {"revenue": 1_100_000_000.0, "cogs": -650_000_000.0,
               "sga": -110_000_000.0, "operating_income": 220_000_000.0,
               "net_income": 160_000_000.0, "total_assets": 5_200_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="한국투자증권", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024, 2025],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    # row 4 = cogs, row 7 = sga (per IS_LAYOUT ordering); column 2 = FY2024, column 3 = FY2025
    assert ws.cell(row=4, column=1).value.startswith("매출원가")
    assert ws.cell(row=4, column=2).value == 600.0
    assert ws.cell(row=4, column=3).value == 650.0  # abs(-650_000_000) / 1_000_000
    assert ws.cell(row=7, column=1).value.startswith("판매비와관리비")
    assert ws.cell(row=7, column=2).value == 100.0
    assert ws.cell(row=7, column=3).value == 110.0  # abs(-110_000_000) / 1_000_000


def test_build_excel_income_tax_negative_value_not_normalized(tmp_path):
    """income_tax is deliberately excluded from sign normalization — a
    negative value is a legitimate tax benefit (verified against Samsung
    Electronics FY2022/2023 real data), not a presentation inconsistency."""
    year_data = {
        2022: {"revenue": 1_000_000_000.0, "income_tax": -50_000_000.0,
               "net_income": 150_000_000.0, "total_assets": 5_000_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="삼성전자", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2022],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    row = next(r for r in range(3, 20)
               if (ws.cell(row=r, column=1).value or "").startswith("법인세비용 "))
    assert ws.cell(row=row, column=2).value == -50.0


def test_build_excel_cover_flags_requested_years_with_no_data(tmp_path):
    """extract_dart legitimately returns fewer valid_years than requested when
    a company has no disclosures for some years (e.g. not yet listed). Cover
    must say so — build_excel is responsible for diffing requested_years
    against valid_years and passing the gap through to _write_cover."""
    year_data = {2023: {"revenue": 1_000_000_000.0, "total_assets": 5_000_000_000.0}}
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2023],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        requested_years=[2020, 2021, 2022, 2023],
    )
    wb = load_workbook(path)
    ws = wb["Cover"]
    all_values = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    joined = " ".join(all_values)
    assert "데이터 없음" in joined
    warning_text = next(v for v in all_values if "FY2020" in v)
    assert "FY2021" in warning_text and "FY2022" in warning_text
    assert "FY2023" not in warning_text  # 2023 has real data — not part of the gap
