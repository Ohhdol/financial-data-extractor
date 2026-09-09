import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def _sample_year_data():
    return {
        2024: {"revenue": 1_000_000_000.0, "cogs": 600_000_000.0,
               "operating_income": 200_000_000.0, "net_income": 150_000_000.0,
               "total_assets": 5_000_000_000.0},
    }


def _raw_by_year_dart():
    return {
        2024: {
            "IS": [
                {"account_nm": "매출액", "thstrm_amount": "1,000,000,000", "ord": "1"},
                {"account_nm": "순수수료손익", "thstrm_amount": "45,000,000", "ord": "2"},
                {"account_nm": "순이자손익", "thstrm_amount": "12,000,000", "ord": "3"},
            ],
            "BS": [
                {"account_nm": "예수부채", "thstrm_amount": "900,000,000", "ord": "1"},
                {"account_nm": "위탁매매미수금", "thstrm_amount": "300,000,000", "ord": "2"},
            ],
            "CF": [
                {"account_nm": "영업활동현금흐름", "thstrm_amount": "50,000,000", "ord": "1"},
            ],
        }
    }


def test_build_excel_writes_raw_dart_accounts_directly_into_is_bs_cf_sheets(tmp_path):
    """Real-world case: 한국투자증권's FY2025 disclosure has no single
    aggregate revenue line — it reports 순수수료손익/순이자손익 instead, which
    have no row in IS_LAYOUT and were previously silently dropped. When DART
    raw data is available, IS/BS/CF sheets must show every disclosed account
    verbatim rather than routing through the canonical layout mapping."""
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="한국투자증권", region="K",
        currency_original="KRW", year_data=_sample_year_data(), valid_years=[2024],
        raw_by_year_dart=_raw_by_year_dart(), krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)

    # ADR 0027: raw-dump amounts are unit-scaled to 백만원 for display
    # consistency with every other sheet (e.g. 45,000,000원 -> 45.0), same as
    # canonical-layout sheets — "미가공" means no semantic account mapping,
    # not that units stay unconverted.
    is_values = [c.value for row in wb["Income Statement"].iter_rows() for c in row if c.value is not None]
    assert "순수수료손익" in is_values
    assert "순이자손익" in is_values
    assert 45.0 in is_values

    bs_values = [c.value for row in wb["Balance Sheet"].iter_rows() for c in row if c.value is not None]
    assert "예수부채" in bs_values
    assert "위탁매매미수금" in bs_values
    assert 900.0 in bs_values

    cf_values = [c.value for row in wb["Cash Flow"].iter_rows() for c in row if c.value is not None]
    assert "영업활동현금흐름" in cf_values
    assert 50.0 in cf_values

    # no separate appendix sheet — the raw dump lives directly in IS/BS/CF
    assert "Raw Data" not in wb.sheetnames


def test_build_excel_uses_canonical_layout_when_no_raw_dart_data(tmp_path):
    """EDGAR (region U) never produces raw_by_year_dart — IS/BS/CF must fall
    back to the canonical layout, since that's the only data available."""
    year_data = _sample_year_data()
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="EdgarCo", region="U",
        currency_original="USD", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1380.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    # canonical layout's fixed revenue row, at its usual row 3 / col 2
    assert ws.cell(row=3, column=2).value == 1000.0  # 1_000_000_000 / UNIT_DIVISOR


def test_write_cover_describes_statements_as_raw_when_raw_statements_true():
    from openpyxl import Workbook
    from modules.excel_builder import _write_cover

    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "회사", "K", "KRW", 1.0, [2024], "2026-08-06",
                 raw_statements=True)
    all_values = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    joined = " ".join(all_values)
    assert "미가공" in joined

    wb2 = Workbook()
    ws2 = wb2.active
    _write_cover(ws2, "회사", "K", "KRW", 1.0, [2024], "2026-08-06",
                 raw_statements=False)
    all_values2 = [str(c.value) for row in ws2.iter_rows() for c in row if c.value]
    assert "미가공" not in " ".join(all_values2)
