import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import modules.dart_client as dart_client

# Regression tests for gaps found via a real smoke test against DART's live
# API for 삼성전자 (corp_code 00126380, FY2024, CFS): short_term_investments
# and accrued_liabilities had no DART_ACCOUNT_MAP entry at all (materially
# large BS line items, ~59T and ~30T KRW respectively, silently blank in
# every generated workbook), and fx_effect's candidate list didn't match
# Samsung's actual phrasing ("현금의 변동" vs. the mapped "현금및현금성자산변동").


def _fake_samsung_shaped_response():
    """A trimmed but real-label-accurate subset of what fnlttSinglAcntAll
    actually returned for 삼성전자 FY2024 CFS — enough rows to exercise the
    account-matching logic for the three gaps, plus enough of the existing
    (already-passing) fields to guard against regressing those."""
    return {
        "status": "000",
        "list": [
            {"sj_div": "IS", "account_nm": "매출액", "thstrm_amount": "300870903000000"},
            {"sj_div": "IS", "account_nm": "매출원가", "thstrm_amount": "186562268000000"},
            {"sj_div": "BS", "account_nm": "자산총계", "thstrm_amount": "514531948000000"},
            {"sj_div": "BS", "account_nm": "단기금융상품", "thstrm_amount": "58909334000000"},
            {"sj_div": "BS", "account_nm": "미지급비용", "thstrm_amount": "29613258000000"},
            {"sj_div": "BS", "account_nm": "현금및현금성자산", "thstrm_amount": "53705579000000"},
            {"sj_div": "CF", "account_nm": "외화환산으로 인한 현금의 변동", "thstrm_amount": "4821010000000"},
            {"sj_div": "CF", "account_nm": "영업활동현금흐름", "thstrm_amount": "72982621000000"},
        ],
    }


def test_extract_dart_populates_short_term_investments_and_accrued_liabilities(monkeypatch):
    def fake_get(url, params, retries=3):
        return _fake_samsung_shaped_response()

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart(
        "fake-key", "00126380", "삼성전자", 2024, 2024, log=lambda *a, **k: None
    )
    metrics = result["year_data"][2024]
    assert metrics["short_term_investments"] == 58909334000000.0
    assert metrics["accrued_liabilities"] == 29613258000000.0
    # existing fields must still work — this gap-fix must not regress them
    assert metrics["cash"] == 53705579000000.0
    assert metrics["total_assets"] == 514531948000000.0


def test_extract_dart_matches_samsung_style_fx_effect_label(monkeypatch):
    def fake_get(url, params, retries=3):
        return _fake_samsung_shaped_response()

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart(
        "fake-key", "00126380", "삼성전자", 2024, 2024, log=lambda *a, **k: None
    )
    metrics = result["year_data"][2024]
    assert metrics["fx_effect"] == 4821010000000.0
