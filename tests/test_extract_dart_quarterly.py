import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import modules.dart_client as dart_client


def _fake_dart_response(revenue_cumulative, total_assets):
    """Builds a minimal fnlttSinglAcntAll-shaped response."""
    return {
        "status": "000",
        "list": [
            {"sj_div": "IS", "account_nm": "매출액", "thstrm_amount": str(revenue_cumulative)},
            {"sj_div": "BS", "account_nm": "자산총계", "thstrm_amount": str(total_assets)},
        ],
    }


def test_extract_dart_quarterly_q1_no_subtraction_needed(monkeypatch):
    def fake_get(url, params, retries=3):
        assert params["reprt_code"] == "11013"  # Q1 cumulative == Q1 standalone
        return _fake_dart_response(revenue_cumulative=1000, total_assets=5000)

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart_quarterly(
        "fake-key", "00126380", "테스트기업", 2024, 1, 2024, 1, log=lambda *a, **k: None
    )
    assert result["quarterly_data"][(2024, 1)]["revenue"] == 1000.0
    assert result["quarterly_data"][(2024, 1)]["total_assets"] == 5000.0


def test_extract_dart_quarterly_q2_subtracts_flow_not_snapshot(monkeypatch):
    responses = {
        "11013": _fake_dart_response(revenue_cumulative=1000, total_assets=5000),  # Q1
        "11012": _fake_dart_response(revenue_cumulative=2200, total_assets=5300),  # H1
    }

    def fake_get(url, params, retries=3):
        return responses[params["reprt_code"]]

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart_quarterly(
        "fake-key", "00126380", "테스트기업", 2024, 2, 2024, 2, log=lambda *a, **k: None
    )
    q2 = result["quarterly_data"][(2024, 2)]
    assert q2["revenue"] == 1200.0       # 2200 - 1000, standalone Q2 flow
    assert q2["total_assets"] == 5300.0  # NOT subtracted — BS snapshot as-disclosed


def test_extract_dart_quarterly_missing_prior_data_returns_none_for_flow(monkeypatch):
    def fake_get(url, params, retries=3):
        if params["reprt_code"] == "11013":
            return {"status": "013", "list": []}  # Q1: no data
        return _fake_dart_response(revenue_cumulative=2200, total_assets=5300)  # H1: has data

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart_quarterly(
        "fake-key", "00126380", "테스트기업", 2024, 2, 2024, 2, log=lambda *a, **k: None
    )
    q2 = result["quarterly_data"][(2024, 2)]
    assert q2["revenue"] is None       # can't compute standalone without Q1 cumulative
    assert q2["total_assets"] == 5300.0  # BS unaffected by missing IS prior period


def test_extract_dart_quarterly_current_fetch_fails_excluded_from_valid_periods(monkeypatch):
    """Current quarter's cumulative fetch fails (e.g. not yet filed) but the
    prior cumulative period succeeds. quarterly_data still gets an entry for
    the current period (all-None, keyed off the prior's key set via
    all_keys), but that period must NOT be reported as valid — it carries
    zero real data."""
    def fake_get(url, params, retries=3):
        if params["reprt_code"] == "11012":  # H1 (current, Q2): not filed yet
            return {"status": "013", "list": []}
        return _fake_dart_response(revenue_cumulative=1000, total_assets=5000)  # Q1 (prior): succeeds

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart_quarterly(
        "fake-key", "00126380", "테스트기업", 2024, 2, 2024, 2, log=lambda *a, **k: None
    )
    q2 = result["quarterly_data"][(2024, 2)]
    assert q2["revenue"] is None
    assert q2["total_assets"] is None
    assert (2024, 2) not in result["valid_periods"]
