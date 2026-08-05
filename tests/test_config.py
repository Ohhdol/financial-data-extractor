import json
import importlib
import sys
import os


def _reload_main_with_config_path(monkeypatch, tmp_path):
    """main.py computes _CONFIG_PATH at import time from os.path.expanduser('~'),
    so we point HOME at a tmp dir before importing/reloading it."""
    monkeypatch.setenv("HOME", str(tmp_path))
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    if "main" in sys.modules:
        del sys.modules["main"]
    import main
    return main


def test_load_config_missing_file_returns_empty_dict(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)
    assert main._load_config() == {}


def test_save_then_load_round_trips_api_keys(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)
    main._save_config({"dart_api_key": "abc123", "anthropic_api_key": "sk-ant-xyz"})
    result = main._load_config()
    assert result["dart_api_key"] == "abc123"
    assert result["anthropic_api_key"] == "sk-ant-xyz"


def test_save_config_merges_does_not_clobber_existing_keys(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)
    main._save_config({"dart_api_key": "abc123"})
    main._save_config({"save_path": "/tmp/out"})
    result = main._load_config()
    assert result["dart_api_key"] == "abc123"
    assert result["save_path"] == "/tmp/out"


def test_app_prefills_dart_key_from_config(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)
    main._save_config({"dart_api_key": "prefilled-key-999"})
    app = main.App()
    try:
        assert app.dart_key_var.get() == "prefilled-key-999"
    finally:
        app.destroy()


def test_run_persists_dart_key_to_config(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)

    def fake_fetch_corp_list(key, log):
        return {"삼성전자": "00126380"}

    def fake_search_company(corp_map, name):
        return [("삼성전자", "00126380")]

    def fake_extract_dart(api_key, corp_code, corp_name, sy, ey, log):
        return {"year_data": {}, "valid_years": [], "raw_by_year": {}}

    def fake_fetch_stock_codes(key, codes, log):
        return {}

    monkeypatch.setattr(main, "fetch_corp_list", fake_fetch_corp_list)
    monkeypatch.setattr(main, "search_company", fake_search_company)
    monkeypatch.setattr(main, "extract_dart", fake_extract_dart)
    monkeypatch.setattr(main, "fetch_stock_codes", fake_fetch_stock_codes)

    app = main.App()
    try:
        app._run("삼성전자", "K", "test-key-777", 2023, 2024, str(tmp_path / "out"))
        assert main._load_config().get("dart_api_key") == "test-key-777"
    finally:
        app.destroy()
