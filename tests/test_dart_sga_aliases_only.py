# tests/test_dart_sga_aliases_only.py — ADR 0029 §6: sga maps aliases only, never components
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest

import modules.dart_client as dart_client

_COMPONENT_OR_ANALOG = [
    "인건비", "종업원급여비용", "대손상각비", "기타의영업비용", "재산관리비",
    "기타사업비용", "사업비_IFRS4", "기타보험사업비용", "기타일반관리비", "리스비용",
]
_TRUE_ALIASES = [
    "판매비와관리비", "판매비및관리비", "판관비", "판매비와 관리비",
    "판매관리비", "판매와관리비", "판매 및 일반관리비", "일반관리비",
]


def test_sga_candidates_exclude_components_and_analogs():
    sga = dart_client.DART_ACCOUNT_MAP["sga"]
    for label in _COMPONENT_OR_ANALOG:
        assert label not in sga, label


def test_sga_candidates_keep_true_aliases():
    sga = dart_client.DART_ACCOUNT_MAP["sga"]
    for label in _TRUE_ALIASES:
        assert label in sga, label


def _extract(monkeypatch, is_rows):
    def fake_get(url, params, retries=3):
        return {"status": "000", "list": [
            {"sj_div": "IS", "account_nm": nm, "thstrm_amount": amt} for nm, amt in is_rows]}
    monkeypatch.setattr(dart_client, "_get", fake_get)
    return dart_client.extract_dart("KEY", "00000000", "테스트", 2024, 2024, lambda *_: None)


@pytest.mark.parametrize("component", ["인건비", "종업원급여비용", "대손상각비", "기타의영업비용"])
def test_component_line_alone_is_not_reported_as_sga(monkeypatch, component):
    # A bank/insurer with no SG&A line must show 판관비 as missing, not a component.
    result = _extract(monkeypatch, [(component, "500000"), ("영업이익", "900000")])
    assert result["year_data"][2024].get("sga") is None


def test_nh_style_alias_still_resolves_to_sga(monkeypatch):
    # NH투자증권 FY2023 labels it 판매와관리비 (FY2025: 판매비와관리비).
    result = _extract(monkeypatch, [("판매와관리비", "952720000000"), ("인건비", "1")])
    assert result["year_data"][2024]["sga"] == 952720000000.0
