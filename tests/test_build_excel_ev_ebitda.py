import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from unittest.mock import MagicMock
from openpyxl import load_workbook
import modules.excel_builder as excel_builder


def test_build_excel_adds_snapshot_column_when_price_lookup_succeeds(monkeypatch, tmp_path):
    monkeypatch.setattr(
        excel_builder.price_lookup, "get_market_cap",
        lambda region, identifier: {"price": 100.0, "shares_outstanding": 1000.0, "ticker": "X"},
    )
    year_data = {2024: {"revenue": 1000.0, "operating_income": 200.0, "dda": 50.0,
                         "long_term_debt": 100.0, "short_term_debt": 20.0, "cash": 30.0}}
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier="005930",
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    header_row = [c.value for c in ws[2]]
    assert any(h and "시가총액" in str(h) for h in header_row)


def test_build_excel_omits_snapshot_column_when_price_lookup_fails(monkeypatch, tmp_path):
    monkeypatch.setattr(excel_builder.price_lookup, "get_market_cap",
                         lambda region, identifier: None)
    year_data = {2024: {"revenue": 1000.0}}
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier="005930",
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    header_row = [c.value for c in ws[2]]
    assert not any(h and "시가총액" in str(h) for h in header_row)


def test_build_excel_no_price_lookup_attempted_when_identifier_is_none(monkeypatch, tmp_path):
    called = []
    monkeypatch.setattr(excel_builder.price_lookup, "get_market_cap",
                         lambda region, identifier: called.append(1) or None)
    year_data = {2024: {"revenue": 1000.0}}
    excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier=None,
    )
    assert called == []
