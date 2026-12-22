# tests/test_recorded_dart_fixtures.py — ADR 0029 §9: real recorded DART responses, offline.
#
# tests/fixtures/dart_recorded_cfs.json holds real fnlttSinglAcntAll (CFS, 11011)
# responses for NH투자증권 FY2023–2025 (a Financial-sector filer whose labels
# drift across years: 판매와관리비→판매비와관리비, 자산총계→자산 총계) and
# 삼성전자 FY2024 (industrial control). The expected values below were checked
# against the pre-change output (git HEAD) — 삼성전자's Metrics sheet is
# byte-for-byte unchanged, NH's kept rows are unchanged, only NH's inapplicable
# and misleading rows moved to N/A.
import json
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest
from openpyxl import load_workbook

import modules.dart_client as dart_client
from modules import sector as sector_rules
from modules.excel_builder import build_excel

_FIXTURE = os.path.join(os.path.dirname(__file__), "fixtures", "dart_recorded_cfs.json")
_RECORDED = json.load(open(_FIXTURE, encoding="utf-8"))
_NH_INDUTY_CODE = "66121"       # DART company.json, verified 2026-09-21
_SAMSUNG_INDUTY_CODE = "264"


def _workbook(monkeypatch, tmp_path, company, induty_code):
    years = _RECORDED[company]

    def fake_get(url, params, retries=3):
        y = str(params["bsns_year"])
        if y in years and params["fs_div"] == "CFS":
            return {"status": "000", "list": years[y]}
        return {"status": "013", "list": []}

    monkeypatch.setattr(dart_client, "_get", fake_get)
    ys = sorted(int(y) for y in years)
    result = dart_client.extract_dart("K", "0", company, ys[0], ys[-1], lambda *_: None)
    path = build_excel(
        output_path=str(tmp_path / f"{company}.xlsx"), company=company, region="K",
        currency_original="KRW", year_data=result["year_data"],
        valid_years=result["valid_years"], raw_by_year_dart=result["raw_by_year"],
        krw_rate=1.0, log=lambda *a, **k: None, include_sap_analysis=True,
        sector=sector_rules.classify_sector(induty_code),
        fs_basis_by_year=result["fs_used_by_year"])
    return load_workbook(path)


def _metrics(wb):
    ws = wb["Financial Metrics"]
    return {str(ws.cell(r, 1).value): [ws.cell(r, c).value for c in range(2, ws.max_column + 1)]
            for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value}


def _cover_text(wb):
    return "\n".join(str(c.value) for row in wb["Cover"].iter_rows() for c in row if c.value)


# ── NH투자증권 ──
_NH_KEPT = {
    "판관비": [952720, 1110899, 1255627],      # label drift: 판매와관리비 → 판매비와관리비
    "영업이익": [725757, 901069, 1420580],
    "당기순이익": [553048, 686638, 1031501],
    "자산총계": [56697893, 62427065, 83385398],  # FY2025 label: "자산 총계"
    "유형자산": [182713, 138608, 114332],
    "ROE(%)": [7.26, 8.46, 10.93],
    "ROA(%)": [0.98, 1.1, 1.24],
    "부채비율(%)": [644.71, 668.87, 783.5],
}


@pytest.fixture
def nh(monkeypatch, tmp_path):
    return _workbook(monkeypatch, tmp_path, "NH투자증권", _NH_INDUTY_CODE)


def test_nh_kept_rows_show_correct_values_across_label_drift(nh):
    metrics = _metrics(nh)
    for name, expected in _NH_KEPT.items():
        assert metrics[name] == expected, name


def test_nh_every_other_metric_row_is_na_in_every_year(nh):
    metrics = _metrics(nh)
    metric_rows = {k: v for k, v in metrics.items()
                   if k in _NH_KEPT or k in sector_rules.not_applicable_metrics("financial")}
    assert set(metric_rows) - set(_NH_KEPT) == set(sector_rules.not_applicable_metrics("financial"))
    for name in sector_rules.not_applicable_metrics("financial"):
        assert metrics[name] == ["N/A"] * 3, name


def test_nh_no_longer_reports_the_wrong_numbers(nh):
    metrics = _metrics(nh)
    # previously 739,473 / −1,195,259 / 0.88 for FY2023 — see ADR 0029 Context
    for name in ("순차입금", "FCF", "이자보상배율(x)"):
        assert metrics[name] == ["N/A"] * 3


def test_nh_workbook_has_no_sap_sheet_and_explains_itself_on_cover(nh):
    assert "SAP Value Proposition" not in nh.sheetnames
    cover = _cover_text(nh)
    assert "금융업" in cover and "미제공" in cover
    assert "연결(CFS)" in cover and "혼재" not in cover


# ── 삼성전자 control ──
def test_samsung_control_output_is_unchanged(monkeypatch, tmp_path):
    wb = _workbook(monkeypatch, tmp_path, "삼성전자", _SAMSUNG_INDUTY_CODE)
    metrics = _metrics(wb)
    assert metrics["매출"] == [300870903]
    assert metrics["영업이익"] == [32725961]
    assert metrics["FCF"] == [21576266]
    assert metrics["순차입금"] == [-36597215]
    assert metrics["유동비율(%)"] == [243.3]
    assert "N/A" not in [v for row in metrics.values() for v in row]
    assert "SAP Value Proposition" in wb.sheetnames
    assert "금융업" not in _cover_text(wb)
