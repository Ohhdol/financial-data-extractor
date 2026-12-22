# tests/test_sector.py — ADR 0029: Financial-sector filer identification + rule table
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
import pytest

from modules import sector
from modules.financial_metrics import calc_metrics


@pytest.mark.parametrize("code", ["66121", "64191", "65110", "64", "6612", "66"])
def test_classify_sector_ksic_64_to_66_is_financial(code):
    assert sector.classify_sector(code) == sector.FINANCIAL


@pytest.mark.parametrize("code", ["264", "26410", "63999", "67000", "", None, "abc", " "])
def test_classify_sector_other_or_unparseable_is_unclassified(code):
    # 264 is 삼성전자's code — the division is its first two digits ("26"), not "264".
    assert sector.classify_sector(code) is None


def test_not_applicable_metrics_unclassified_is_empty():
    assert sector.not_applicable_metrics(None) == {}


def test_financial_rule_table_partitions_every_calc_metrics_row():
    # ADR 0029 consequence: a new metric row must be classified explicitly, or it
    # silently defaults to applicable for Financial-sector filers.
    df = pd.DataFrame({2024: {"revenue": 1.0}}).T
    df.index.name = "year"
    emitted = set(calc_metrics(df).index)
    kept = set(sector.FINANCIAL_KEPT_METRICS)
    na = set(sector.not_applicable_metrics(sector.FINANCIAL))
    assert kept | na == emitted
    assert kept & na == set()


def test_financial_rule_table_matches_adr_0029():
    na = sector.not_applicable_metrics(sector.FINANCIAL)
    assert set(sector.FINANCIAL_KEPT_METRICS) == {
        "영업이익", "당기순이익", "판관비", "유형자산", "자산총계",
        "ROE(%)", "ROA(%)", "부채비율(%)",
    }
    # misleading, not merely inapplicable — the ones that used to render wrong numbers
    for metric in ("순차입금", "FCF", "이자보상배율(x)"):
        assert metric in na
    # revenue family is N/A pending phase B, not silently kept
    for metric in ("매출", "영업이익률(%)", "순이익률(%)", "판관비율(%)", "매출성장률(%)"):
        assert metric in na
    assert all(reason.strip() for reason in na.values())


# ── DART company.json industry-code lookup ──────────────────────────
import modules.dart_client as dart_client
# Bound at import time so conftest's autouse network-blocking patch can't replace it.
from modules.dart_client import fetch_industry_code as real_fetch_industry_code


class _Resp:
    def __init__(self, payload):
        self._payload = payload

    def raise_for_status(self):
        pass

    def json(self):
        return self._payload


def test_fetch_industry_code_returns_code(monkeypatch):
    monkeypatch.setattr(dart_client.requests, "get",
                        lambda *a, **k: _Resp({"status": "000", "induty_code": "66121"}))
    assert real_fetch_industry_code("KEY", "00120182") == "66121"


def test_fetch_industry_code_no_data_status_returns_none(monkeypatch):
    monkeypatch.setattr(dart_client.requests, "get",
                        lambda *a, **k: _Resp({"status": "013", "message": "no data"}))
    assert real_fetch_industry_code("KEY", "00120182") is None


def test_fetch_industry_code_never_raises(monkeypatch):
    # Lookup failure must degrade to "unclassified", never block a run.
    def boom(*a, **k):
        raise dart_client.requests.ConnectionError("network down")
    monkeypatch.setattr(dart_client.requests, "get", boom)
    assert real_fetch_industry_code("KEY", "00120182") is None
