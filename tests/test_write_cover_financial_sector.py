# tests/test_write_cover_financial_sector.py — ADR 0029: Cover discloses classification, N/A reasons, SAP omission
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook, load_workbook

from modules import sector as sector_rules
from modules.excel_builder import _write_cover, build_excel


def _cover_text(**kw):
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "테스트증권", "K", "KRW", 1.0, [2023, 2024], "2026-09-21", **kw)
    return "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)


def test_cover_financial_sector_states_classification_and_every_na_reason():
    text = _cover_text(sector="financial")
    assert "금융업" in text
    for reason in set(sector_rules.not_applicable_metrics("financial").values()):
        assert reason in text, reason


def test_cover_financial_sector_names_the_na_metrics_it_explains():
    text = _cover_text(sector="financial")
    for metric in ("순차입금", "FCF", "재고자산", "매출"):
        assert metric in text


def test_cover_financial_sector_adds_leverage_footnote():
    assert "부채비율" in _cover_text(sector="financial")
    assert "구조적" in _cover_text(sector="financial")


def test_cover_without_sector_has_no_financial_content():
    text = _cover_text()
    assert "금융업" not in text
    assert "N/A" not in text


def test_cover_states_sap_sheet_omission_when_requested_for_financial_filer():
    text = _cover_text(sector="financial", sap_omitted=True)
    assert "SAP Value Proposition" in text
    assert "미제공" in text


# ── build_excel wiring: SAP sheet is not generated for Financial-sector filers ──
_YEAR_DATA = {
    2023: {"operating_income": 100.0, "net_income": 80.0, "total_assets": 5000.0,
           "total_liabilities": 4500.0, "stockholders_equity": 500.0,
           "operating_cashflow": -300.0, "capex": -10.0},
}


def _build(tmp_path, sector):
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트증권", region="K",
        currency_original="KRW", year_data=_YEAR_DATA, valid_years=[2023],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        include_sap_analysis=True, sector=sector)
    return load_workbook(path)


def test_build_excel_omits_sap_sheet_for_financial_sector(tmp_path):
    wb = _build(tmp_path, "financial")
    assert "SAP Value Proposition" not in wb.sheetnames
    cover = "\n".join(str(c.value) for row in wb["Cover"].iter_rows() for c in row if c.value)
    assert "SAP Value Proposition" in cover and "미제공" in cover


def test_build_excel_still_builds_sap_sheet_when_unclassified(tmp_path):
    assert "SAP Value Proposition" in _build(tmp_path, None).sheetnames
