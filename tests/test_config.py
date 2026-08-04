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
