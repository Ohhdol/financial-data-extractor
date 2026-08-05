import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


def test_run_quarterly_mode_calls_extract_dart_quarterly_and_builds_labeled_filename(monkeypatch, tmp_path):
    captured = {}

    def fake_fetch_corp_list(key, log):
        return {"삼성전자": "00126380"}

    def fake_search_company(corp_map, name):
        return [("삼성전자", "00126380")]

    def fake_extract_dart_quarterly(api_key, corp_code, corp_name, sy, sq, ey, eq, log):
        return {
            "quarterly_data": {(2024, 1): {"revenue": 1000.0}},
            "valid_periods": [(2024, 1)],
            "_currency": "KRW",
        }

    def fake_build_excel(**kwargs):
        captured.update(kwargs)
        return kwargs["output_path"]

    monkeypatch.setattr(main, "fetch_corp_list", fake_fetch_corp_list)
    monkeypatch.setattr(main, "search_company", fake_search_company)
    monkeypatch.setattr(main, "extract_dart_quarterly", fake_extract_dart_quarterly)
    monkeypatch.setattr(main, "build_excel", fake_build_excel)

    app = main.App()
    try:
        app.period_type_var.set("quarterly")
        app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
        assert captured["quarterly_periods"] == [(2024, 1)]
        assert "FY2024Q1" in captured["output_path"]
    finally:
        app.destroy()
