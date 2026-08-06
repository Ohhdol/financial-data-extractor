import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


def test_run_passes_stock_code_as_price_lookup_identifier(monkeypatch, tmp_path):
    captured = {}

    # _run's DART branch calls _save_config({"dart_api_key": ...}) on success —
    # must be mocked, not just left unmocked, or this test would write the
    # literal "test-key" string over the real ~/.financial_extractor.json,
    # destroying the user's actual saved DART API key.
    monkeypatch.setattr(main, "_save_config", lambda data: None)
    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"삼성전자": "00126380"})
    monkeypatch.setattr(main, "search_company", lambda cm, name: [("삼성전자", "00126380")])
    monkeypatch.setattr(main, "extract_dart", lambda *a, **k: {
        "year_data": {2024: {"revenue": 1000.0}}, "valid_years": [2024], "raw_by_year": {}})
    monkeypatch.setattr(main, "fetch_stock_codes",
                         lambda key, codes, log: {"00126380": "005930"})

    def fake_build_excel(**kwargs):
        captured.update(kwargs)
        return kwargs["output_path"]

    monkeypatch.setattr(main, "build_excel", fake_build_excel)

    app = main.App()
    # _run() early-returns unless self._running is True; normally set by
    # _start() before the worker thread invokes _run(). Direct-call tests
    # must set it explicitly to reach the build_excel() call.
    app._running = True
    try:
        app._run("삼성전자", "K", "test-key", 2024, 2024, str(tmp_path))
        assert captured.get("price_lookup_identifier") == "005930"
    finally:
        app.destroy()


def test_run_degrades_gracefully_when_fetch_stock_codes_raises(monkeypatch, tmp_path):
    """fetch_stock_codes failing (e.g. corpCode.xml network hiccup) must not
    abort the DART extraction — extract_dart/build_excel should still run,
    with price_lookup_identifier=None, per ADR 0022's graceful-degradation
    principle ("rather than erroring out the whole extraction")."""
    captured = {}

    monkeypatch.setattr(main, "_save_config", lambda data: None)
    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"삼성전자": "00126380"})
    monkeypatch.setattr(main, "search_company", lambda cm, name: [("삼성전자", "00126380")])

    def raising_fetch_stock_codes(key, codes, log):
        raise RuntimeError("corpCode.xml fetch failed")

    monkeypatch.setattr(main, "fetch_stock_codes", raising_fetch_stock_codes)

    extract_dart_calls = []

    def fake_extract_dart(*a, **k):
        extract_dart_calls.append((a, k))
        return {"year_data": {2024: {"revenue": 1000.0}}, "valid_years": [2024], "raw_by_year": {}}

    monkeypatch.setattr(main, "extract_dart", fake_extract_dart)

    def fake_build_excel(**kwargs):
        captured.update(kwargs)
        return kwargs["output_path"]

    monkeypatch.setattr(main, "build_excel", fake_build_excel)

    app = main.App()
    app._running = True
    try:
        app._run("삼성전자", "K", "test-key", 2024, 2024, str(tmp_path))
        assert len(extract_dart_calls) == 1
        assert "price_lookup_identifier" in captured
        assert captured.get("price_lookup_identifier") is None
    finally:
        app.destroy()
