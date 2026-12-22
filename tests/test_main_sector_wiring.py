# tests/test_main_sector_wiring.py — ADR 0029: main passes the classified sector to build_excel
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


def _stub_annual(monkeypatch, induty_code, captured):
    monkeypatch.setattr(main, "_save_config", lambda data: None)
    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"NH투자증권": "00120182"})
    monkeypatch.setattr(main, "search_company", lambda cm, name: [("NH투자증권", "00120182")])
    monkeypatch.setattr(main, "fetch_stock_codes", lambda key, codes, log: {})
    monkeypatch.setattr(main, "extract_dart", lambda *a, **k: {
        "year_data": {2024: {"operating_income": 1.0}}, "valid_years": [2024], "raw_by_year": {}})
    looked_up = []
    monkeypatch.setattr(main, "fetch_industry_code",
                        lambda key, corp: looked_up.append(corp) or induty_code)
    monkeypatch.setattr(main, "build_excel",
                        lambda **kw: captured.update(kw) or kw["output_path"])
    return looked_up


def _run_annual(tmp_path):
    app = main.App()
    app._running = True
    try:
        app._run("NH투자증권", "K", "test-key", 2024, 2024, str(tmp_path))
    finally:
        app.destroy()


def test_run_passes_financial_sector_for_ksic_66(monkeypatch, tmp_path):
    captured = {}
    looked_up = _stub_annual(monkeypatch, "66121", captured)
    _run_annual(tmp_path)
    assert looked_up == ["00120182"]
    assert captured["sector"] == "financial"


def test_run_passes_no_sector_for_non_financial_filer(monkeypatch, tmp_path):
    captured = {}
    _stub_annual(monkeypatch, "264", captured)
    _run_annual(tmp_path)
    assert captured["sector"] is None


def test_run_passes_no_sector_when_industry_lookup_fails(monkeypatch, tmp_path):
    captured = {}
    _stub_annual(monkeypatch, None, captured)
    _run_annual(tmp_path)
    assert captured["sector"] is None


def test_run_quarterly_passes_financial_sector(monkeypatch, tmp_path):
    captured = {}
    monkeypatch.setattr(main, "_save_config", lambda data: None)
    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"NH투자증권": "00120182"})
    monkeypatch.setattr(main, "search_company", lambda cm, name: [("NH투자증권", "00120182")])
    monkeypatch.setattr(main, "extract_dart_quarterly", lambda *a, **k: {
        "quarterly_data": {(2024, 1): {"operating_income": 1.0}}, "valid_periods": [(2024, 1)]})
    monkeypatch.setattr(main, "fetch_industry_code", lambda key, corp: "66121")
    monkeypatch.setattr(main, "build_excel",
                        lambda **kw: captured.update(kw) or kw["output_path"])
    app = main.App()
    app._running = True
    try:
        app._run_quarterly("NH투자증권", "test-key", 2024, 1, 2024, 1, str(tmp_path))
    finally:
        app.destroy()
    assert captured["sector"] == "financial"
