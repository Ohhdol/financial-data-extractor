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


def _response_with_sga(sga_amount: str):
    return {
        "status": "000",
        "list": [
            {"sj_div": "IS", "account_nm": "매출액", "thstrm_amount": "1000000000"},
            {"sj_div": "IS", "account_nm": "매출원가", "thstrm_amount": "600000000"},
            {"sj_div": "IS", "account_nm": "판매비와관리비", "thstrm_amount": sga_amount},
            {"sj_div": "BS", "account_nm": "자산총계", "thstrm_amount": "5000000000"},
        ],
    }


def test_extract_dart_normalizes_expense_sign_flip_across_years(monkeypatch):
    """Regression test: 한국투자증권's real DART disclosure (verified against
    production data) shows 판매비와관리비 as positive in FY2024
    (1,179,828,562,406) but negative in FY2025 (-1,374,251,321,182) for the
    exact same line item — a filer-side presentation inconsistency, not a
    real sign change. This bug previously only got "fixed" at the Excel
    display layer (excel_builder.py's _write_canonical_statement), which
    left Financial Metrics (built from extract_dart's year_data directly,
    never touching that display-layer function) still showing the raw,
    unnormalized negative value. The fix belongs at the source."""
    def fake_get(url, params, retries=3):
        year = params.get("bsns_year")
        if year == "2024":
            return _response_with_sga("1179828562406")
        return _response_with_sga("-1374251321182")

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart(
        "fake-key", "corp", "한국투자증권", 2024, 2025, log=lambda *a, **k: None
    )
    assert result["year_data"][2024]["sga"] == 1179828562406.0
    assert result["year_data"][2025]["sga"] == 1374251321182.0  # abs() normalized


def test_extract_dart_income_tax_negative_value_not_normalized(monkeypatch):
    """income_tax must NOT be normalized — a negative value is a real,
    legitimate tax benefit (verified against Samsung Electronics FY2022/2023
    real data), not a presentation inconsistency like sga/cogs."""
    def fake_get(url, params, retries=3):
        return {
            "status": "000",
            "list": [
                {"sj_div": "IS", "account_nm": "매출액", "thstrm_amount": "1000000000"},
                {"sj_div": "IS", "account_nm": "법인세비용", "thstrm_amount": "-50000000"},
            ],
        }

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart(
        "fake-key", "corp", "삼성전자", 2022, 2022, log=lambda *a, **k: None
    )
    assert result["year_data"][2022]["income_tax"] == -50000000.0
