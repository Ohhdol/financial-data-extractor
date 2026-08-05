"""The DART API key must never reach the GUI log pane.

DART calls go through requests + raise_for_status(), and an HTTPError's message
embeds the full request URL, which for DART includes ?crtfc_key=<API key>. Any
log line that interpolates str(e) therefore prints the user's key verbatim.
"""
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest
import requests

import main

_SECRET_KEY = "SECRETKEY123deadbeefcafe"
_LEAKY_MESSAGE = (
    "404 Client Error: Not Found for url: "
    f"https://opendart.fss.or.kr/api/corpCode.xml?crtfc_key={_SECRET_KEY}"
)


def _drain_log(app) -> str:
    lines = []
    while not app._log_q.empty():
        msg, _tag = app._log_q.get_nowait()
        lines.append(str(msg))
    return "\n".join(lines)


@pytest.fixture
def app(monkeypatch):
    # never touch the real ~/.financial_extractor.json from a test
    monkeypatch.setattr(main, "_save_config", lambda data: None)
    # never actually pop open a Finder/Explorer window
    monkeypatch.setattr(main._sp, "run", lambda *a, **k: None)
    a = main.App()
    a._running = True
    try:
        yield a
    finally:
        a.destroy()


def test_stock_code_lookup_failure_does_not_log_api_key(app, monkeypatch, tmp_path):
    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"삼성전자": "00126380"})
    monkeypatch.setattr(main, "search_company", lambda m, n: [("삼성전자", "00126380")])

    def boom(*a, **k):
        raise requests.exceptions.HTTPError(_LEAKY_MESSAGE)

    monkeypatch.setattr(main, "fetch_stock_codes", boom)
    monkeypatch.setattr(main, "extract_dart", lambda *a, **k: {
        "year_data": {2024: {"revenue": 1000.0}}, "valid_years": [2024], "raw_by_year": {}})
    monkeypatch.setattr(main, "build_excel", lambda **kw: kw["output_path"])

    app._run("삼성전자", "K", _SECRET_KEY, 2024, 2024, str(tmp_path))

    log = _drain_log(app)
    assert _SECRET_KEY not in log, f"DART API key leaked into the GUI log:\n{log}"
    assert "crtfc_key" not in log
    assert "종목코드 조회 실패" in log, "the failure must still be reported to the user"
    assert "HTTPError" in log, "the exception type is still useful and must be shown"


def test_corp_list_failure_does_not_log_api_key(app, monkeypatch, tmp_path):
    def boom(*a, **k):
        raise requests.exceptions.HTTPError(_LEAKY_MESSAGE)

    monkeypatch.setattr(main, "fetch_corp_list", boom)

    app._run("삼성전자", "K", _SECRET_KEY, 2024, 2024, str(tmp_path))

    log = _drain_log(app)
    assert _SECRET_KEY not in log, f"DART API key leaked into the GUI log:\n{log}"
    assert "DART 목록 로드 실패" in log


def test_extract_dart_failure_does_not_log_api_key(app, monkeypatch, tmp_path):
    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"삼성전자": "00126380"})
    monkeypatch.setattr(main, "search_company", lambda m, n: [("삼성전자", "00126380")])
    monkeypatch.setattr(main, "fetch_stock_codes", lambda *a, **k: {"00126380": "005930"})

    def boom(*a, **k):
        raise requests.exceptions.HTTPError(_LEAKY_MESSAGE)

    monkeypatch.setattr(main, "extract_dart", boom)

    app._run("삼성전자", "K", _SECRET_KEY, 2024, 2024, str(tmp_path))

    log = _drain_log(app)
    assert _SECRET_KEY not in log, f"DART API key leaked into the GUI log:\n{log}"
    assert "DART 추출 실패" in log
