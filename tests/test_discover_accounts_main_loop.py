"""The discovery batch must survive a sampled company that has no data.

extract_dart's no-data path returns {k: pd.DataFrame() for k in
("year_data", "raw_by_year", "Metrics Raw")} — so raw_by_year is an empty
DataFrame, not a dict. .values() on a DataFrame doesn't raise; it yields numpy
arrays, which then blow up on the nested .values() call and abort a whole
~50-company run.
"""
import sys
import os
import types
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
import pytest

import discover_accounts as discover_accounts_module


_NO_DATA_RESULT = {k: pd.DataFrame()
                   for k in ("year_data", "raw_by_year", "Metrics Raw")}

_WITH_DATA_RESULT = {
    "year_data": {2025: {"revenue": 1000.0}},
    "valid_years": [2025],
    "raw_by_year": {2025: {
        "IS": [{"account_nm": "완전히새로운계정과목", "thstrm_amount": "1234", "sj_div": "IS"}],
        "BS": [],
        "CF": [],
    }},
}


@pytest.fixture
def stubbed_discovery(monkeypatch, tmp_path):
    """Stubs everything main() reaches out to, and returns the recorder dicts."""
    fake_anthropic = types.ModuleType("anthropic")
    fake_anthropic.Anthropic = lambda **kw: object()
    monkeypatch.setitem(sys.modules, "anthropic", fake_anthropic)

    monkeypatch.setattr("builtins.input", lambda *a, **k: "fake-dart-key")
    monkeypatch.setattr(discover_accounts_module, "_get_anthropic_key",
                        lambda: "fake-anthropic-key")
    monkeypatch.setattr(discover_accounts_module, "fetch_listed_corp_codes",
                        lambda key, log=print: [])
    monkeypatch.setattr(discover_accounts_module, "sample_listed_companies",
                        lambda listed, n=50: [
                            ("무데이터기업", "00000001", "000001"),
                            ("정상기업", "00000002", "000002"),
                        ])
    monkeypatch.setattr(discover_accounts_module, "load_golden_dataset", lambda path: {})

    seen = {}

    def fake_propose(unmapped, client=None):
        seen["unmapped"] = unmapped
        return []

    monkeypatch.setattr(discover_accounts_module, "propose_mappings", fake_propose)
    monkeypatch.setattr(discover_accounts_module, "write_review_file",
                        lambda proposals, path: seen.setdefault("review_path", path))
    monkeypatch.chdir(tmp_path)
    return seen


def test_main_loop_skips_company_with_no_data_and_continues(stubbed_discovery, monkeypatch):
    queried = []

    def fake_extract_dart(api_key, corp_code, name, sy, ey, log=None):
        queried.append(name)
        return _NO_DATA_RESULT if name == "무데이터기업" else _WITH_DATA_RESULT

    monkeypatch.setattr(discover_accounts_module, "extract_dart", fake_extract_dart)

    discover_accounts_module.main()

    assert queried == ["무데이터기업", "정상기업"], (
        "the no-data company must be skipped, not abort the batch before the next company"
    )
    labels = [u["label"] for u in stubbed_discovery["unmapped"]]
    assert "완전히새로운계정과목" in labels, (
        "the following company's unmapped labels must still be collected"
    )


def test_main_loop_survives_every_company_having_no_data(stubbed_discovery, monkeypatch):
    monkeypatch.setattr(discover_accounts_module, "extract_dart",
                        lambda *a, **k: _NO_DATA_RESULT)
    discover_accounts_module.main()
    assert stubbed_discovery["unmapped"] == []
