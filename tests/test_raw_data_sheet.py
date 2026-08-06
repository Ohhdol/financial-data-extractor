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


def test_build_excel_raw_data_sheet_includes_accounts_absent_from_canonical_layout(tmp_path):
    """Real-world case: 한국투자증권's FY2025 disclosure has no single
    aggregate revenue line — it reports 순수수료손익/순이자손익 instead, which
    have no row in IS_LAYOUT and were previously silently dropped. Raw Data
    must include them verbatim regardless of canonical-layout mapping."""
    year_data = _sample_year_data()
    raw_by_year_dart = {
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
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="한국투자증권", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=raw_by_year_dart, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    assert "Raw Data" in wb.sheetnames
    ws = wb["Raw Data"]
    all_values = [c.value for row in ws.iter_rows() for c in row if c.value is not None]
    assert "순수수료손익" in all_values
    assert "순이자손익" in all_values
    assert "예수부채" in all_values
    assert "위탁매매미수금" in all_values
    assert 45_000_000.0 in all_values
    assert 900_000_000.0 in all_values


def test_build_excel_raw_data_sheet_absent_when_no_raw_data(tmp_path):
    """EDGAR extractions (region U) never produce raw_by_year_dart — the
    sheet must not appear (and must not crash) when there's nothing to show."""
    year_data = _sample_year_data()
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="EdgarCo", region="U",
        currency_original="USD", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1380.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    assert "Raw Data" not in wb.sheetnames


def test_write_cover_lists_raw_data_sheet_only_when_present():
    from openpyxl import Workbook
    from modules.excel_builder import _write_cover

    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "회사", "K", "KRW", 1.0, [2024], "2026-08-06",
                 has_raw_data=True)
    all_values = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    assert any("Raw Data" in v for v in all_values)

    wb2 = Workbook()
    ws2 = wb2.active
    _write_cover(ws2, "회사", "K", "KRW", 1.0, [2024], "2026-08-06",
                 has_raw_data=False)
    all_values2 = [str(c.value) for row in ws2.iter_rows() for c in row if c.value]
    assert not any("Raw Data" in v for v in all_values2)
