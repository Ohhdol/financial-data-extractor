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


def test_build_excel_ev_ebitda_converts_market_cap_to_krw_for_edgar(monkeypatch, tmp_path):
    """Regression test for a currency mismatch: main._to_krw converts ALL EDGAR
    values to KRW before build_excel is called, so net_debt and ttm_ebitda are
    KRW — but price_lookup.get_market_cap never converts currency, so
    price * shares_outstanding is raw USD for a US ticker. Adding USD to KRW
    made `ev` off by the FX rate (~1380x too small on the market-cap term),
    which for a large US company yields a plausible-looking but meaningless
    multiple (and can flip sign outright when net_debt is negative).

    Apple-scale figures, all monetary year_data already KRW-converted at 1380:
      market_cap (USD) = 200 * 15e9              = 3.0e12 USD
      market_cap_krw   = 3.0e12 * 1380           = 4.14e15 KRW
      ttm_ebitda       = 1.656e14 + 1.518e13     = 1.8078e14 KRW
      net_debt         = 1.242e14 + 2.76e13 - 8.28e13 = 6.9e13 KRW
      ev/ebitda        = (4.14e15 + 6.9e13) / 1.8078e14 = 23.28
    Without the conversion the result is ~0.4x — a nonsense multiple.
    """
    monkeypatch.setattr(
        excel_builder.price_lookup, "get_market_cap",
        lambda region, identifier: {
            "price": 200.0, "shares_outstanding": 15_000_000_000.0, "ticker": identifier,
        },
    )
    krw_rate = 1380.0
    usd_year_data = {
        2024: {
            "revenue": 390_000_000_000.0,
            "operating_income": 120_000_000_000.0,
            "dda": 11_000_000_000.0,
            "long_term_debt": 90_000_000_000.0,
            "short_term_debt": 20_000_000_000.0,
            "cash": 60_000_000_000.0,
        }
    }
    # mirrors main._to_krw: every monetary field is converted before build_excel
    year_data = {yr: {k: v * krw_rate for k, v in d.items()}
                 for yr, d in usd_year_data.items()}

    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="Apple Inc.", region="U",
        currency_original="USD", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=krw_rate, log=lambda *a, **k: None,
        price_lookup_identifier="AAPL",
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
    assert ev_ebitda_value == 23.28, (
        f"expected EV/EBITDA ~23.28x (market_cap converted to KRW), got {ev_ebitda_value} "
        "(a value near 0.4 means market_cap stayed in USD while net_debt/EBITDA were KRW)"
    )
    assert 1.0 < ev_ebitda_value < 100.0, "EV/EBITDA must be a sane multiple"


def test_build_excel_ev_ebitda_krw_rate_one_is_a_noop_for_dart(monkeypatch, tmp_path):
    """The market_cap->KRW conversion must not disturb the DART path, where
    krw_rate is always 1.0 and the quote is already KRW."""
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
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier="005930",
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    snap_col = ws.max_column
    for row in ws.iter_rows(min_row=3):
        if row[0].value == "EV/EBITDA":
            assert row[snap_col - 1].value == 8.83
            break
    else:
        raise AssertionError("EV/EBITDA row not found")


def test_build_excel_ev_ebitda_snapshot_rendered_when_ratio_is_exactly_zero(monkeypatch, tmp_path):
    """Regression test for ADR 0024 edge case: snapshot_values was gated by
    `if ev_ebitda` (truthy), so a genuine ev_ebitda == 0.0 (a real, computed
    ratio — not a failure) produced snapshot_label set but snapshot_values
    None, which write_period_sheet renders as a trailing column filled with
    "–" placeholders. ADR 0024 requires that an empty trailing column be
    omitted entirely, not rendered blank — and a genuine 0.0 ratio should
    still be shown, not treated as "missing". market_cap and net_debt are
    both engineered to net to exactly 0 (market_cap=0 via price=0, net_debt=0
    via long_term_debt=short_term_debt=cash=0), while ttm_ebitda stays
    nonzero, so ev_ebitda = 0 / ttm_ebitda = 0.0 exactly.
    """
    monkeypatch.setattr(
        excel_builder.price_lookup, "get_market_cap",
        lambda region, identifier: {"price": 0.0, "shares_outstanding": 1000.0, "ticker": "X"},
    )
    year_data = {
        2024: {
            "revenue": 1000.0, "operating_income": 200.0, "dda": 50.0,
            "long_term_debt": 0.0, "short_term_debt": 0.0, "cash": 0.0,
        }
    }
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier="005930",
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    header_row = [c.value for c in ws[2]]
    assert any(h and "시가총액" in str(h) for h in header_row), (
        "snapshot column with a genuine ev_ebitda == 0.0 must still be rendered, "
        "not omitted or left blank"
    )
    snap_col = ws.max_column
    ev_ebitda_value = None
    for row in ws.iter_rows(min_row=3):
        if row[0].value == "EV/EBITDA":
            ev_ebitda_value = row[snap_col - 1].value
            break
    assert ev_ebitda_value == 0.0, (
        f"expected the snapshot column to contain the genuine ratio 0.0, got {ev_ebitda_value!r}"
    )


def test_build_excel_omits_snapshot_column_when_net_debt_is_nan(monkeypatch, tmp_path):
    """Regression test for a missing NaN guard: the net_debt lookup only
    checked `is not None`, not `pd.isna(...)`, unlike the equivalent check in
    the pre-existing metrics-writing loop. When the latest period's debt
    fields (long_term_debt/short_term_debt) are absent while an earlier
    period has real values, calc_metrics()'s pandas-backed 순차입금 row
    coerces the missing cell to NaN (not None) — which used to pass the
    `is not None` check, propagate through ev/ev_ebitda as NaN, and get
    silently written into a real cell. The snapshot column must be omitted
    entirely in this case, matching a genuinely failed computation.
    """
    monkeypatch.setattr(
        excel_builder.price_lookup, "get_market_cap",
        lambda region, identifier: {"price": 100.0, "shares_outstanding": 1000.0, "ticker": "X"},
    )
    year_data = {
        2023: {"revenue": 900.0, "operating_income": 180.0, "dda": 40.0,
               "long_term_debt": 100.0, "short_term_debt": 20.0, "cash": 30.0},
        # Latest period (2024) has no debt/cash fields at all -> calc_metrics
        # sets 순차입금 to None for this column, but because 2023's column in
        # the same DataFrame row holds a real float, pandas coerces the
        # whole float64 row and this cell becomes NaN, not None.
        2024: {"revenue": 1000.0, "operating_income": 200.0, "dda": 50.0},
    }
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2023, 2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier="005930",
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    header_row = [c.value for c in ws[2]]
    assert not any(h and "시가총액" in str(h) for h in header_row), (
        "snapshot column must be omitted when the latest period's net_debt is NaN, "
        "not rendered with a garbage/NaN value"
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
