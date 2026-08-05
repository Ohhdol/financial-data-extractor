import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


def test_run_passes_stock_code_as_price_lookup_identifier(monkeypatch, tmp_path):
    captured = {}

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
