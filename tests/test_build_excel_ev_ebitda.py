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


def test_build_excel_ev_ebitda_snapshot_uses_consistent_units(monkeypatch, tmp_path):
    """Regression test for a units bug: market_cap (raw KRW, from price *
    shares_outstanding) was divided by UNIT_DIVISOR before summing with
    net_debt/ttm_ebitda (both raw, undivided KRW from calc_metrics /
    calc_ttm_ebitda), producing an EV dominated by the wrong-scale net_debt
    term and a near-zero, meaningless EV/EBITDA multiple. All three terms
    must stay in the same (raw KRW) unit so the ratio is correct.

    Uses realistic large-cap magnitudes (~100 trillion KRW market cap) so
    that the bug (~0.5x) and the correct result (~8.83x) are clearly
    distinguishable — a narrow "plausible multiple" range wouldn't catch a
    smaller-scale version of this bug.
    """
    monkeypatch.setattr(
        excel_builder.price_lookup, "get_market_cap",
        lambda region, identifier: {
            "price": 50_000.0, "shares_outstanding": 2_000_000_000.0, "ticker": "X",
        },
    )
    year_data = {
        2024: {
            "revenue": 5_000_000_000_000.0,
            "operating_income": 10_000_000_000_000.0,
            "dda": 2_000_000_000_000.0,
            "long_term_debt": 5_000_000_000_000.0,
            "short_term_debt": 3_000_000_000_000.0,
            "cash": 2_000_000_000_000.0,
        }
    }
    # market_cap = 50_000 * 2e9 = 1e14
    # net_debt = 5e12 + 3e12 - 2e12 = 6e12
    # ttm_ebitda = operating_income + dda = 1e13 + 2e12 = 1.2e13
    # ev_ebitda = (1e14 + 6e12) / 1.2e13 = 8.833... -> rounds to 8.83
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier="005930",
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    snap_col = ws.max_column
    ev_ebitda_value = None
    for row in ws.iter_rows(min_row=3):
        if row[0].value == "EV/EBITDA":
            ev_ebitda_value = row[snap_col - 1].value
            break
    assert ev_ebitda_value is not None, "EV/EBITDA row not found in Financial Metrics sheet"
    assert ev_ebitda_value == 8.83, (
        f"expected EV/EBITDA ~8.83x (consistent raw-KRW units), got {ev_ebitda_value} "
        "(a value near 0.5 indicates the market_cap/UNIT_DIVISOR unit-mismatch bug)"
    )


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
